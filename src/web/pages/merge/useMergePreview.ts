/** The merge as it would come out with the decisions so far, asked again after every decision. */
import { useEffect, useState } from 'react';
import { previewMerge, type MergePreview } from '../../../shared/api/change-requests';
import { call } from '../../api/call';
import { isCancelled, toApiError, type ApiError } from '../../api/client';
import type { Resolutions } from './decisions';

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
  // asked again whenever the decisions object changes; a newer decision cancels the request
  // in flight, so an older answer never replaces a newer one
  useEffect(() => {
    const controller = new AbortController();
    if (!requestId) return;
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
    return () => controller.abort();
  }, [requestId, resolutions]);
  return { preview, error };
}
