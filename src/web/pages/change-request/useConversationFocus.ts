/**
 * Where focus goes in a change request's conversation: to the comment a link names
 * (`#comment-N`, as a notification gives), loading earlier activity until it is there; and, after
 * "Show earlier activity", to the first item loaded (the oldest, shown first) rather than the page.
 */
import { useEffect, useRef, type RefObject } from 'react';
import { useLocation } from 'react-router-dom';

const COMMENT_IN_ADDRESS = /^#(comment-\d+)$/;

function focusOn(element: HTMLElement): void {
  // items are not tab stops; focus is put on them only from here
  element.tabIndex = -1;
  element.scrollIntoView?.({ block: 'center' });
  element.focus();
}

export function useConversationFocus({
  conversation,
  earlier,
  busy,
}: {
  /** holds the timeline's items */
  conversation: RefObject<HTMLElement | null>;
  /** loads earlier activity; null when it is all here */
  earlier: (() => void) | null;
  busy: boolean;
}): (() => void) | null {
  const { hash } = useLocation();
  const reached = useRef<string | null>(null);
  // the first item when "Show earlier activity" was pressed: focus moves once another is first
  const firstBefore = useRef<Element | null | undefined>(undefined);
  const firstItem = (): HTMLElement | null =>
    conversation.current?.querySelector<HTMLElement>('.timeline > .tl-item') ?? null;
  // after every render: what is wanted may only now be on the page
  useEffect(() => {
    if (busy) return;
    if (firstBefore.current !== undefined) {
      const first = firstItem();
      if (first && first !== firstBefore.current) {
        firstBefore.current = undefined;
        focusOn(first);
      } else if (!earlier) {
        // everything is loaded and nothing new is shown first (only replies came): stop waiting
        firstBefore.current = undefined;
      }
      return;
    }
    const wanted = COMMENT_IN_ADDRESS.exec(hash)?.[1];
    if (!wanted || reached.current === hash) return;
    const comment = document.getElementById(wanted);
    if (comment) {
      reached.current = hash;
      focusOn(comment);
    } else if (earlier) {
      earlier();
    } else {
      // all activity is here and the comment is not: it was deleted, so stop looking
      reached.current = hash;
    }
  });
  return earlier
    ? (): void => {
        firstBefore.current = firstItem();
        earlier();
      }
    : null;
}
