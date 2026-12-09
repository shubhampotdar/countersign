/**
 * The two ways a component talks to the server: `useApi` loads what a page shows, `useAction` runs
 * what a button or form asks for. Both leave cancelled requests alone and keep failures in one
 * shape, so pages only decide what to show.
 */
import { useCallback, useEffect, useRef, useState } from 'react';
import { useToast } from '../toast';
import { type ApiError, isCancelled, request, toApiError } from './client';

export interface ApiState<T> {
  /** the last response; kept while a reload is in flight so the page does not flash */
  data: T | null;
  error: ApiError | null;
  loading: boolean;
  /** load the same path again */
  reload: () => void;
}

/**
 * Load a GET endpoint and keep its response. A new `path` loads again (null loads nothing); a
 * request that a newer one replaced is aborted, so a slow response never overwrites a newer one.
 */
export function useApi<T>(path: string | null): ApiState<T> {
  const [data, setData] = useState<T | null>(null);
  const [error, setError] = useState<ApiError | null>(null);
  /** bumped by reload, so the same path is requested again */
  const [generation, setGeneration] = useState(0);
  /** the request the current data or error answers */
  const [settled, setSettled] = useState<{ path: string; generation: number } | null>(null);

  useEffect(() => {
    if (path === null) return;
    const controller = new AbortController();
    request<T>(path, { signal: controller.signal })
      .then((result) => {
        if (controller.signal.aborted) return;
        setData(result);
        setError(null);
        setSettled({ path, generation });
      })
      .catch((e: unknown) => {
        if (controller.signal.aborted || isCancelled(e)) return;
        setError(toApiError(e));
        setSettled({ path, generation });
      });
    return () => controller.abort();
  }, [path, generation]);

  const reload = useCallback(() => setGeneration((n) => n + 1), []);
  // loading from the first render with a new path, not one render later when the request starts
  const loading = path !== null && (settled?.path !== path || settled.generation !== generation);
  return { data, error, loading, reload };
}

export interface Action {
  /** true while a run is in flight; buttons that start one are disabled meanwhile */
  busy: boolean;
  /**
   * Run `work`, which also does whatever follows success. A failure is shown as a toast, unless
   * `handled` returns true for it; a cancelled request is ignored. Resolves to whether it succeeded.
   */
  run: (work: () => Promise<void>, handled?: (e: ApiError) => boolean) => Promise<boolean>;
}

export function useAction(): Action {
  const toast = useToast();
  const [busy, setBusy] = useState(false);
  const mounted = useRef(true);
  useEffect(() => {
    mounted.current = true;
    return () => {
      mounted.current = false;
    };
  }, []);
  const run = useCallback(
    async (work: () => Promise<void>, handled?: (e: ApiError) => boolean) => {
      setBusy(true);
      try {
        await work();
        return true;
      } catch (e) {
        if (isCancelled(e)) return false;
        const error = toApiError(e);
        if (!handled?.(error)) toast('error', error.message);
        return false;
      } finally {
        // the work may have navigated away from the component that started it
        if (mounted.current) setBusy(false);
      }
    },
    [toast],
  );
  return { busy, run };
}
