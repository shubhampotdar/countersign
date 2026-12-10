/**
 * Telling the bell its count is out of date: a page that marks notifications read or unread calls
 * `recountUnread`, and the bell, wherever it is, asks the server again.
 */
import { useEffect } from 'react';

const changes = new EventTarget();
const RECOUNT = 'recount';

export function recountUnread(): void {
  changes.dispatchEvent(new Event(RECOUNT));
}

/** Calls `recount` each time a page says the count changed. */
export function useOnRecount(recount: () => void): void {
  useEffect(() => {
    changes.addEventListener(RECOUNT, recount);
    return () => changes.removeEventListener(RECOUNT, recount);
  }, [recount]);
}
