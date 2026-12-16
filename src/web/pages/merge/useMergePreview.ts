/** The merge as it would come out with the decisions so far, asked again after every decision. */
import { useCallback, useEffect, useRef, useState } from 'react';
import { previewMerge, type MergePreview } from '../../../shared/api/change-requests';
import { call } from '../../api/call';
import { isCancelled, toApiError, type ApiError } from '../../api/client';
import { useAskAgain } from '../../api/useAskAgain';
import type { Resolutions } from './decisions';

const NONE_SET_ASIDE: Resolutions = {};

/**
 * How long typing must pause before the preview is asked for again. The server works on a
 * cancelled request to the end and allows each person a few tasks at a time (429 past that), so a
 * preview per key would fill that allowance and refuse the merge itself.
 */
export const PREVIEW_PAUSE_MS = 400;

export interface MergePreviewState {
  preview: MergePreview | null;
  error: ApiError | null;
  /** asks again at once, with the same decisions: Try again, and after a refused merge */
  askAgain: () => void;
}

export function useMergePreview(
  requestId: string | undefined,
  resolutions: Resolutions,
  /** the first conflict of the page to show */
  conflictsFrom = 0,
  /**
   * decisions held but not sent (set aside until their page is seen): asked about only so the
   * preview says which went away with their conflict (`gone`)
   */
  setAside: Resolutions = NONE_SET_ASIDE,
): MergePreviewState {
  const [preview, setPreview] = useState<MergePreview | null>(null);
  const [error, setError] = useState<ApiError | null>(null);
  /** the first preview is asked for at once; later ones once the decisions stop changing */
  const asked = useRef(false);
  /** bumped to ask again, at once, while the merged file is still being checked */
  const [again, setAgain] = useState(0);
  const answeredAgain = useRef(0);
  /** the page asked for last: turning to another goes at once */
  const askedFrom = useRef(conflictsFrom);
  // asked again whenever the decisions object changes; a newer decision cancels the request
  // in flight, so an older answer never replaces a newer one
  useEffect(() => {
    const controller = new AbortController();
    if (!requestId) return;
    const ask = (): void => {
      asked.current = true;
      call(previewMerge, {
        params: { id: requestId },
        body: {
          resolutions,
          conflictsFrom,
          ...(Object.keys(setAside).length ? { held: Object.keys(setAside) } : {}),
        },
        // it works out what a merge would do and changes nothing
        onlyAsks: true,
        signal: controller.signal,
      })
        .then((next) => {
          setPreview(next);
          setError(null);
        })
        .catch((e: unknown) => {
          if (!isCancelled(e)) setError(toApiError(e));
        });
    };
    // the first ask, an ask again and another page go at once; a change of decisions waits for a pause
    const now =
      !asked.current || again !== answeredAgain.current || conflictsFrom !== askedFrom.current;
    answeredAgain.current = again;
    askedFrom.current = conflictsFrom;
    if (now) {
      ask();
      return () => controller.abort();
    }
    const timer = setTimeout(ask, PREVIEW_PAUSE_MS);
    return () => {
      clearTimeout(timer);
      controller.abort();
    };
  }, [requestId, resolutions, conflictsFrom, setAside, again]);
  const askAgain = useCallback(() => setAgain((n) => n + 1), []);
  // while the server is still writing and checking the merged file, Merge is held and the
  // preview asked for again
  useAskAgain(preview, preview?.checkingMergedFile === true, askAgain);
  return { preview, error, askAgain };
}
