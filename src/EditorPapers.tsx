import { memo, type RefObject, useLayoutEffect, useMemo, useState } from 'react';
import { mountedSheets, visibleSheets, windowPagesFrom } from './editor-visible-pages';
import { pageFurniture, pageMargins, printedPageNumber, type PageSettings } from './types';
import { sanitizeImportedHtml } from './document-html';

type StoryChange = { index: number; settings: PageSettings };
const px = 96 / 25.4;

export function usePaperWindow(workspace: RefObject<HTMLElement | null>, stack: RefObject<HTMLElement | null>,
  count: number, height: number, zoom: number, changes: readonly StoryChange[]) {
  const [window, setWindow] = useState({start:0, end:6});
  useLayoutEffect(() => {
    const viewport = workspace.current, owner = stack.current;
    if (!viewport || !owner || count < windowPagesFrom) return;
    let frame = 0;
    const update = () => {
      frame = 0;
      const visible = visibleSheets(owner, viewport, count, height);
      setWindow(previous => previous.start === visible.start && previous.end === visible.end ? previous : visible);
    };
    const schedule = () => { if (!frame) frame = requestAnimationFrame(update); };
    const observer = new ResizeObserver(schedule);
    observer.observe(viewport);
    viewport.addEventListener('scroll', schedule, { passive:true });
    update();
    return () => {
      observer.disconnect();
      viewport.removeEventListener('scroll', schedule);
      cancelAnimationFrame(frame);
    };
  }, [workspace, stack, count, height, zoom]);
  return useMemo(() => mountedSheets(count, window, changes), [count, window, changes]);
}

// Do not parse the same image- or table-heavy story on every key stroke,
// or once per page. Only the PAGE field changes between identical stories.
export const EditorPapers = memo(function EditorPapers({ page, count, sheets, height, changes }: {
  page: PageSettings; count: number; sheets: readonly number[]; height: number; changes: readonly StoryChange[];
}) {
  const resolve = useMemo(() => {
    const cache = new Map<string, string>();
    return (html: string | undefined, text: string) => {
      const key = html ? 'h:' + html : 't:' + text;
      let safe = cache.get(key);
      if (safe === undefined) {
        if (html) safe = sanitizeImportedHtml(html).html;
        else {
          const p = document.createElement('p');
          p.textContent = text;
          safe = p.outerHTML;
        }
        cache.set(key, safe);
      }
      return { __html: safe };
    };
  }, [page, changes]);

  return <div className="paper-backgrounds" aria-hidden="true" data-sheet-count={count}>
    {sheets.map(index => {
      const number = printedPageNumber(index, page.pageNumberStart, changes);
      let settings = page, first = 0;
      for (let j = changes.length-1; j >= 0; --j) {
        if (changes[j].index <= index) { settings = changes[j].settings; first = changes[j].index; break; }
      }
      const furniture = pageFurniture(settings, number, index === first);
      const margins = pageMargins(settings);
      const horizontal = { left: margins.left * px, right: margins.right * px };
      const top = (settings.headerDistance ?? Math.max(0, margins.top / 2 - 3)) * px;
      const bottom = (settings.footerDistance ?? Math.max(0, margins.bottom / 2 - 3)) * px;
      return <div key={index} className="paper" data-sheet-index={index}
        style={{ top: index * (height + 24), height }}>
        <div className="paper-header document-furniture" style={{ ...horizontal, top }}
          dangerouslySetInnerHTML={resolve(furniture.headerHtml, furniture.header)} />
        <div className="paper-footer" style={{ ...horizontal, bottom }}>
          <div className="document-furniture" dangerouslySetInnerHTML={resolve(furniture.footerHtml, furniture.footer)} />
          {furniture.pageNumbers && !/data-page-number/.test((furniture.headerHtml || '') + (furniture.footerHtml || '')) &&
            <span>{number}</span>}
        </div>
      </div>;
    })}
  </div>;
});
