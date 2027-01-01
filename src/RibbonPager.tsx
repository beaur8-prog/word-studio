import { useCallback, useLayoutEffect, useRef, useState, type ReactNode } from 'react';
import { ChevronLeft, ChevronRight } from 'lucide-react';

/** Keep the real command groups mounted, including their inputs and popovers.
 * When the row overflows, advance to the next clipped group, not a fixed pixel step. */
export function RibbonPager({ children, tabs = false }: { children?: ReactNode; tabs?: boolean }) {
  const rail = useRef<HTMLDivElement>(null);
  const [edges, setEdges] = useState({ left: false, right: false });
  const update = useCallback(() => {
    const element = rail.current!, bar = element.parentElement!;
    // The tab arrows have no permanent slot. Exclude their own width when
    // deciding whether all the tabs now fit (e.g. after maximising).
    const overflow = bar.scrollWidth - (tabs ? element.offsetWidth : 0) > bar.clientWidth + 1;
    const left = overflow && bar.scrollLeft > 1;
    const right = overflow && bar.scrollLeft + bar.clientWidth < bar.scrollWidth - 1;
    setEdges(old => old.left === left && old.right === right ? old : { left, right });
  }, [tabs]);
  useLayoutEffect(() => {
    const element = rail.current!, bar = element.parentElement!;
    // Browser focus scrolling only considers the scrollport. A sticky rail
    // can still hide the focused button, even after ArrowRight or F10.
    const revealFocus = () => {
      const target = bar.ownerDocument.activeElement;
      if (!(target instanceof HTMLElement) || !bar.contains(target) || element.contains(target) ||
          !target.matches(':focus-visible') || target.closest('.popover') || bar.scrollWidth <= bar.clientWidth) return;
      const box = target.getBoundingClientRect();
      const start = bar.getBoundingClientRect().left + 3;
      const end = element.getBoundingClientRect().left - 3;
      if (box.left < start) bar.scrollLeft += box.left - start;
      else if (box.right > end) bar.scrollLeft += box.right - end;
    };
    bar.scrollLeft = 0;
    const observer = new ResizeObserver(() => { update(); revealFocus(); });
    const observeGroups = () => {
      observer.disconnect();
      observer.observe(bar);
      for (const group of bar.children) observer.observe(group);
    };
    const changes = new MutationObserver(observeGroups);
    changes.observe(bar, { childList: true });
    observeGroups();
    bar.addEventListener('scroll', update);
    bar.addEventListener('focusin', revealFocus);
    update();
    return () => {
      changes.disconnect(); observer.disconnect();
      bar.removeEventListener('scroll', update);
      bar.removeEventListener('focusin', revealFocus);
    };
  }, [update]);
  function advance(forward: boolean) {
    const element = rail.current!, bar = element.parentElement!;
    const start = bar.getBoundingClientRect().left + parseFloat(getComputedStyle(bar).paddingLeft);
    const end = element.getBoundingClientRect().left;
    const width = end - start;
    const groups = Array.from(bar.children)
      .filter(group => group !== element && !group.classList.contains('tab-spacer'))
      .map(group => group.getBoundingClientRect());
    const target = forward ? groups.find(g => g.right > end + 1) : groups.reverse().find(g => g.left < start - 1);
    // A single group can exceed the visible area in a narrow split window.
    // Stop at its far edge before advancing to the neighbouring group.
    let distance = forward ? width : -width;
    if (target) {
      const near = forward ? target.left - start : target.right - end;
      const far = forward ? target.right - end : target.left - start;
      distance = (forward ? near > 1 : near < -1) ? near : far;
    }
    bar.scrollBy({ left: Math.max(-width, Math.min(distance, width)) });
    // A second pointer or keyboard command may precede the scroll event.
    // Keep disabled arrows in sync with the newly visible groups.
    update();
  }
  return <div ref={rail} className={tabs ? 'tab-pager' : 'ribbon-pager'}>
    {(edges.left || edges.right) && <>
      <button type="button" data-ribbon-page aria-label={tabs ? '이전 탭 보기' : '이전 도구 그룹'} disabled={!edges.left}
        onMouseDown={event => event.preventDefault()} onClick={() => advance(false)}><ChevronLeft size={18}/></button>
      <button type="button" data-ribbon-page aria-label={tabs ? '다음 탭 보기' : '다음 도구 그룹'} disabled={!edges.right}
        onMouseDown={event => event.preventDefault()} onClick={() => advance(true)}><ChevronRight size={18}/></button>
    </>}
    {children}
  </div>;
}
