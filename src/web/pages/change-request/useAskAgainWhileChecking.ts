/**
 * While the server is still writing and checking the file a merge would make, the change request
 * says so among its blockers and Merge is held; the page loads again until the check is done. The
 * server waits up to 10 s for the check before it answers, so this works as a long poll.
 */
import { useEffect } from 'react';
import { ASK_AGAIN_MS } from '../merge/useMergePreview';

export function useAskAgainWhileChecking(checking: boolean, reload: () => void): void {
  useEffect(() => {
    if (!checking) return undefined;
    const timer = setTimeout(reload, ASK_AGAIN_MS);
    return () => clearTimeout(timer);
  }, [checking, reload]);
}
