import { useLayoutEffect, useRef, useState, type ReactNode } from 'react';
import { ChevronLeft, ChevronRight } from 'lucide-react';

/** Keep the real command groups mounted, including their inputs and popovers.
 * When the row overflows, advance to the next clipped group, not a fixed pixel step. */
export function RibbonPager({ children }: { children: ReactNode }) {
  const rail = useRef<HTMLDivElement>(null);
  const [edges, setEdges] = useState({ left: false, right: false });
  useLayoutEffect(() => {
    const element = rail.current!, bar = element.parentElement!;
    const update = () => {
      const left = bar.scrollLeft > 1;
      const right = bar.scrollLeft + bar.clientWidth < bar.scrollWidth - 1;
      setEdges(old => old.left === left && old.right === right ? old : { left, right });
    };
    bar.scrollLeft = 0;
    const observer = new ResizeObserver(update);
    observer.observe(bar);
    for (const group of bar.querySelectorAll('.ribbon-group')) observer.observe(group);
    bar.addEventListener('scroll', update);
    update();
    return () => { observer.disconnect(); bar.removeEventListener('scroll', update); };
  }, []);
  function advance(forward: boolean) {
    const element = rail.current!, bar = element.parentElement!;
    const start = bar.getBoundingClientRect().left + parseFloat(getComputedStyle(bar).paddingLeft);
    const end = element.getBoundingClientRect().left;
    const width = end - start;
    const groups = Array.from(bar.querySelectorAll('.ribbon-group'), group => group.getBoundingClientRect());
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
  }
  return <div ref={rail} className="android-ribbon-pager">
    {(edges.left || edges.right) && <>
      <button type="button" data-ribbon-page aria-label="이전 도구 그룹" disabled={!edges.left}
        onMouseDown={event => event.preventDefault()} onClick={() => advance(false)}><ChevronLeft size={18}/></button>
      <button type="button" data-ribbon-page aria-label="다음 도구 그룹" disabled={!edges.right}
        onMouseDown={event => event.preventDefault()} onClick={() => advance(true)}><ChevronRight size={18}/></button>
    </>}
    {children}
  </div>;
}
