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
        })
        .catch((e: unknown) => {
          if (!isCancelled(e)) setError(toApiError(e));
        });
    };
    if (!asked.current) {
      ask();
      return () => controller.abort();
    }
    const timer = setTimeout(ask, PREVIEW_PAUSE_MS);
    return () => {
      clearTimeout(timer);
      controller.abort();
    };
  }, [requestId, resolutions]);
  return { preview, error };
}
