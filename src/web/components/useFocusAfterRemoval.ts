/**
 * A confirmed removal (a member, a token, a session) takes away the row whose button opened the
 * dialog, and the browser drops focus to the page's body. After `removed()`, focus goes to the
 * list's heading as soon as the focused control is gone, so a keyboard or screen reader user
 * stays in the list.
 */
import { useEffect, useRef, type RefObject } from 'react';

export function useFocusAfterRemoval<T extends HTMLElement>(): {
  /** for the list's heading, which needs `tabIndex={-1}` */
  headingRef: RefObject<T | null>;
  /** call once the removal succeeded */
  removed: () => void;
} {
  const headingRef = useRef<T | null>(null);
  const waiting = useRef(false);
  // after every render: the list may have been loaded again without the row
  useEffect(() => {
    if (!waiting.current) return;
    const active = document.activeElement;
    if (active && active !== document.body && active.isConnected) return;
    waiting.current = false;
    headingRef.current?.focus();
  });
  return {
    headingRef,
    removed: () => {
      waiting.current = true;
    },
  };
}
