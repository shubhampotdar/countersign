/**
 * While a page holds work not yet saved (edits, merge decisions), closing the tab or leaving the
 * site asks first, in the browser's own words. The work is kept past the tab too (kept.ts); this
 * is the warning that it has not gone anywhere yet.
 */
import { useEffect } from 'react';

function askFirst(event: BeforeUnloadEvent): void {
  event.preventDefault();
}

export function useWarnBeforeLeaving(unsaved: boolean): void {
  useEffect(() => {
    if (!unsaved) return;
    window.addEventListener('beforeunload', askFirst);
    return () => window.removeEventListener('beforeunload', askFirst);
  }, [unsaved]);
}
