import { useState } from 'react';
import type { Editor } from '@tiptap/core';
import { documentMetadata } from '../document-history';
import { addReviewComment, commentLocation, commentQuote, updateReviewComment } from '../review-comments';

export function PhoneComments({
  editor,
  readOnly,
  close,
}: {
  editor: Editor;
  readOnly: boolean;
  close: () => void;
}) {
  const [selection] = useState(() => ({ from: editor.state.selection.from, to: editor.state.selection.to }));
  const [quote] = useState(() => commentQuote(editor, selection));
  const [text, setText] = useState('');
  const [feedback, say] = useState('');
  const [page, setPage] = useState(0);
  const comments = documentMetadata.getState(editor.state)?.comments || [];
  const pageSize = 10;
  const pages = Math.max(1, Math.ceil(comments.length / pageSize));
  const current = Math.min(page, pages - 1);
  function locate(id: string) {
    const range = commentLocation(editor, id);
    if (!range) {
      say('문서 전체 메모이거나 연결된 본문이 삭제됐습니다.');
      return;
    }
    close();
    requestAnimationFrame(() => {
      if (!editor.isDestroyed) editor.chain().focus().setTextSelection(range).scrollIntoView().run();
    });
  }
  return (
    <div className="phone-comments">
      {!readOnly && (
        <form
          onSubmit={(event) => {
            event.preventDefault();
            if (!addReviewComment(editor, text, selection))
              return say('메모를 추가할 수 없습니다. 수량과 내용을 확인하세요.');
            setText('');
            setPage(Math.floor(comments.length / pageSize));
            say('메모를 추가했습니다.');
          }}
        >
          <p>{quote ? '선택한 본문에 메모 추가' : '문서 전체에 메모 추가'}</p>
          {quote && <blockquote>{quote}</blockquote>}
          <label>
            메모 내용
            <textarea maxLength={100000} rows={3} value={text} onChange={(event) => setText(event.target.value)} />
          </label>
          <button className="primary" type="submit" disabled={!text.trim()}>
            메모 추가
          </button>
        </form>
      )}
      <p role="status">{feedback}</p>
      <h3>메모 {comments.length}개</h3>
      {comments.slice(current * pageSize, (current + 1) * pageSize).map((c) => (
        <article key={c.id}>
          <strong>
            {c.author || '나'}
            {c.resolved && ' · 해결됨'}
          </strong>
          {c.quote && <blockquote>{c.quote}</blockquote>}
          <p>{c.text}</p>
          <div>
            {!readOnly && (
              <>
                <button onClick={() => locate(c.id)}>본문으로 이동</button>
                <button
                  onClick={() => {
                    updateReviewComment(editor, c.id, 'toggle');
                    say(c.resolved ? '메모를 다시 열었습니다.' : '메모를 해결했습니다.');
                  }}
                >
                  {c.resolved ? '다시 열기' : '해결'}
                </button>
                <button
                  onClick={() => {
                    updateReviewComment(editor, c.id, 'remove');
                    say('메모를 삭제했습니다. 실행 취소로 복구할 수 있습니다.');
                  }}
                >
                  메모 삭제
                </button>
              </>
            )}
          </div>
        </article>
      ))}
      {pages > 1 && (
        <div className="android-action-row">
          <button disabled={current === 0} onClick={() => setPage(current - 1)}>
            이전 메모
          </button>
          <span>
            {current + 1}/{pages}
          </span>
          <button disabled={current + 1 === pages} onClick={() => setPage(current + 1)}>
            다음 메모
          </button>
        </div>
      )}
    </div>
  );
}
