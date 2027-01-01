import { useEffect, useRef } from 'react';

// Keep the idle delay for short edits. During sustained typing the first
// keystroke fixes a deadline that later edits cannot keep postponing.
function createTimer() {
  let idle: number | undefined, deadline: number | undefined;
  let pending: (() => void) | undefined;
  const cancel = () => {
    window.clearTimeout(idle);
    window.clearTimeout(deadline);
    idle = deadline = pending = undefined;
  };
  const flush = () => {
    const write = pending;
    cancel();
    write?.();
  };
  const schedule = (write: () => void) => {
    pending = write;
    window.clearTimeout(idle);
    idle = window.setTimeout(flush, 600);
    deadline ??= window.setTimeout(flush, 2000);
  };
  return { schedule, flush, cancel };
}

export function useRecoveryTimer() {
  const timer = useRef<ReturnType<typeof createTimer> | null>(null);
  timer.current ??= createTimer();
  useEffect(() => {
    const { flush, cancel } = timer.current!;
    const visibility = () => { if (document.visibilityState === 'hidden') flush(); };
    document.addEventListener('visibilitychange', visibility);
    window.addEventListener('pagehide', flush);
    window.addEventListener('blur', flush);
    return () => {
      document.removeEventListener('visibilitychange', visibility);
      window.removeEventListener('pagehide', flush);
      window.removeEventListener('blur', flush);
      cancel();
    };
  }, []);
  return timer.current;
}
