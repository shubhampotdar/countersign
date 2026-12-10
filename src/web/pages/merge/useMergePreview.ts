/** The merge as it would come out with the decisions so far, asked again after every decision. */
import { useEffect, useRef, useState } from 'react';
import { previewMerge, type MergePreview } from '../../../shared/api/change-requests';
import { call } from '../../api/call';
import { isCancelled, toApiError, type ApiError } from '../../api/client';
import type { Resolutions } from './decisions';

/**
 * How long typing must pause before the preview is asked for again. The server works on a
 * cancelled request to the end and allows each person a few tasks at a time (429 past that), so a
 * preview per key would fill that allowance and refuse the merge itself.
 */
export const PREVIEW_PAUSE_MS = 400;

/**
 * While the server is still writing and checking the merged file (`checkingMergedFile`), Merge is
 * held and the preview is asked for again. The server waits up to 10 s for the check before it
 * answers, so asking again at once works as a long poll; this pause only keeps a fast answer from
 * turning into a tight loop.
 */
export const ASK_AGAIN_MS = 500;

export interface MergePreviewState {
  preview: MergePreview | null;
  error: ApiError | null;
}

export function useMergePreview(
  requestId: string | undefined,
  resolutions: Resolutions,
): MergePreviewState {
  const [preview, setPreview] = useState<MergePreview | null>(null);
  const [error, setError] = useState<ApiError | null>(null);
  /** the first preview is asked for at once; later ones once the decisions stop changing */
  const asked = useRef(false);
  // asked again whenever the decisions object changes; a newer decision cancels the request
  // in flight, so an older answer never replaces a newer one
  useEffect(() => {
    const controller = new AbortController();
    if (!requestId) return;
    /** the next ask: after a pause in deciding, or again while the merged file is checked */
    let timer: ReturnType<typeof setTimeout> | undefined;
    const ask = (): void => {
      asked.current = true;
      call(previewMerge, {
        params: { id: requestId },
        body: { resolutions },
        signal: controller.signal,
      })
        .then((next) => {
          setPreview(next);
          setError(null);
          if (next.checkingMergedFile) timer = setTimeout(ask, ASK_AGAIN_MS);
        })
        .catch((e: unknown) => {
          if (!isCancelled(e)) setError(toApiError(e));
        });
    };
    if (!asked.current) {
      ask();
      return () => {
        clearTimeout(timer);
        controller.abort();
      };
    }
    timer = setTimeout(ask, PREVIEW_PAUSE_MS);
    return () => {
      clearTimeout(timer);
      controller.abort();
    };
  }, [requestId, resolutions]);
  return { preview, error };
}
