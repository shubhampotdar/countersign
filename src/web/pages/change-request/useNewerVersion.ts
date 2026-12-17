/**
 * Whether a newer version of the draft than the page shows was saved since it was loaded. The
 * page loads once, so without this a comparison open while someone saves went on showing the
 * older version for good. The draft's newest version (one, which is cheap) is asked for every
 * NEWEST_EVERY_MS and whenever the tab is shown again; the page offers the newer version rather
 * than swapping it in under a person reading the changes.
 */
import { useEffect, useState } from 'react';
import type { VersionView } from '../../../shared/api/records';
import { listDraftVersions } from '../../../shared/api/drafts';
import { call } from '../../api/call';

export const NEWEST_EVERY_MS = 30_000;

/** The draft's newest version when it is not `shownId`; null while it is, or while not known. */
export function useNewerVersion(draftId: number | null, shownId: number): VersionView | null {
  const [newest, setNewest] = useState<VersionView | null>(null);
  useEffect(() => {
    if (draftId === null) return;
    let gone = false;
    const ask = (): void => {
      call(listDraftVersions, { params: { id: draftId }, query: { limit: '1' } }).then(
        (page) => {
          if (!gone) setNewest(page.items[0] ?? null);
        },
        // a check in the background: one that fails says nothing, and the next asks again
        () => undefined,
      );
    };
    const shown = (): void => {
      if (!document.hidden) ask();
    };
    const timer = window.setInterval(ask, NEWEST_EVERY_MS);
    document.addEventListener('visibilitychange', shown);
    return () => {
      gone = true;
      window.clearInterval(timer);
      document.removeEventListener('visibilitychange', shown);
    };
  }, [draftId]);
  return newest && newest.id !== shownId ? newest : null;
}
