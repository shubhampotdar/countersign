/**
 * The two ways a component talks to the server: `useApi` loads what a page shows, `useAction` runs
 * what a button or form asks for. Both leave cancelled requests alone and keep failures in one
 * shape, so pages only decide what to show.
 */
import { useCallback, useEffect, useRef, useState } from 'react';
import type { EndpointSpec, ResponseBody } from '../../shared/api';
import { useOptionalIdentity } from '../identity/IdentityProvider';
import { focusIfLost } from '../components/focus-landing';
import { useToast } from '../toast';
import { urlOf, type CallInput, checkedResponse } from './call';
import {
  type ApiError,
  isCancelled,
  onMaybeChanged,
  onSignedIn,
  request,
  toApiError,
} from './client';

export interface ApiState<T> {
  /** the response for this path; kept while a reload of the same path is in flight */
  data: T | null;
  /** why this path could not be loaded; null while it is loading again */
  error: ApiError | null;
  loading: boolean;
  /** load the same path again */
  reload: () => void;
  /** load it again, asking the server to try work that stopped now rather than say it stopped */
  askAgain: () => void;
}

/** What one request answered, and which request it was. */
interface Answer<T> {
  path: string;
  generation: number;
  data: T | null;
  error: ApiError | null;
}

/**
 * Load a GET endpoint and keep its response. A new input loads again (null loads nothing); a
 * request that a newer one replaced is aborted, so a slow response never overwrites a newer one,
 * and nothing loaded for an earlier input is ever returned for this one.
 */
export function useApi<E extends EndpointSpec>(
  endpoint: E,
  input: CallInput<E> | null,
): ApiState<ResponseBody<E>> {
  return usePath(input === null ? null : urlOf(endpoint, input), endpoint);
}

/** useApi by the request's path, which tells one input from another. */
function usePath<E extends EndpointSpec>(
  path: string | null,
  endpoint: E,
): ApiState<ResponseBody<E>> {
  type T = ResponseBody<E>;
  const [answer, setAnswer] = useState<Answer<T> | null>(null);
  /** bumped by reload, so the same path is requested again */
  const [generation, setGeneration] = useState(0);
  /** the next load was asked for again by the person: the server is to try now */
  const freshNext = useRef(false);

  useEffect(() => {
    if (path === null) return;
    const controller = new AbortController();
    const fresh = freshNext.current;
    freshNext.current = false;
    request<unknown>(path, { signal: controller.signal, fresh })
      .then((value) => {
        if (controller.signal.aborted) return;
        setAnswer({ path, generation, data: checkedResponse(endpoint, value), error: null });
      })
      .catch((e: unknown) => {
        if (controller.signal.aborted || isCancelled(e)) return;
        // a failed reload keeps what the path showed before
        setAnswer((was) => ({
          path,
          generation,
          data: was?.path === path ? was.data : null,
          error: toApiError(e),
        }));
      });
    return () => controller.abort();
  }, [path, generation, endpoint]);

  const reload = useCallback(() => setGeneration((n) => n + 1), []);
  const askAgain = useCallback(() => {
    freshNext.current = true;
    setGeneration((n) => n + 1);
  }, []);
  const forPath = answer?.path === path ? answer : null;
  // refused because the session had ended: load again once the person is signed back in
  const waitingForSignIn = forPath?.error?.reason === 'signed-out';
  useEffect(() => (waitingForSignIn ? onSignedIn(reload) : undefined), [waitingForSignIn, reload]);
  // a change ran out of time: show what the server holds now, whether or not it was made
  useEffect(() => (path === null ? undefined : onMaybeChanged(reload)), [path, reload]);
  // loading from the first render with a new path, not one render later when the request starts
  const loading = path !== null && forPath?.generation !== generation;
  return {
    data: forPath?.data ?? null,
    error: loading ? null : (forPath?.error ?? null),
    loading,
    reload,
    askAgain,
  };
}

export interface Action {
  /** true while a run is in flight; buttons that start one are disabled meanwhile */
  busy: boolean;
  /** the last run's failure, for a dialog to show inside itself; null once a new run starts */
  failure: ApiError | null;
  /** whether the last run did not go through (refused, failed or handled by the page); false before any */
  failed: boolean;
  /**
   * Run `work`, which also does whatever follows success. A failure is shown as a toast (or kept
   * in `failure` for a dialog), unless `handled` returns true for it; a cancelled request is
   * ignored. Resolves to whether it succeeded.
   */
  run: (work: () => Promise<void>, handled?: (e: ApiError) => boolean) => Promise<boolean>;
  /** the run's outcome is not known yet and is being asked for again: "Still saving" */
  stillWorking: boolean;
  /** for a call's `onStillWorking` */
  onStillWorking: () => void;
}

/**
 * `inDialog`: the action belongs to an open dialog, which shows its own failure. A toast would sit
 * under the dialog's backdrop, out of reach and hidden from screen readers.
 */
export function useAction({ inDialog = false }: { inDialog?: boolean } = {}): Action {
  const toast = useToast();
  const refresh = useOptionalIdentity()?.refresh;
  const [busy, setBusy] = useState(false);
  const [failure, setFailure] = useState<ApiError | null>(null);
  const [failed, setFailed] = useState(false);
  const [stillWorking, setStillWorking] = useState(false);
  const mounted = useRef(true);
  const onStillWorking = useCallback(() => {
    if (mounted.current) setStillWorking(true);
  }, []);
  /** the control that started the action: back on it if the page took the focus meanwhile */
  const startedFrom = useRef<Element | null>(null);
  useEffect(() => {
    if (busy) return;
    // back where the person was, once that control can take focus again (Pause, now Turn on again)
    focusIfLost(startedFrom.current);
    startedFrom.current = null;
  }, [busy]);
  useEffect(() => {
    mounted.current = true;
    return () => {
      mounted.current = false;
    };
  }, []);
  const run = useCallback(
    async (work: () => Promise<void>, handled?: (e: ApiError) => boolean) => {
      startedFrom.current = document.activeElement;
      setBusy(true);
      setFailure(null);
      setFailed(false);
      setStillWorking(false);
      try {
        await work();
        return true;
      } catch (e) {
        if (isCancelled(e)) return false;
        if (mounted.current) setFailed(true);
        const error = toApiError(e);
        // a refusal of what the page offered: a setting or your role changed since it loaded
        if (error.status === 403) void refresh?.().catch(() => undefined);
        if (handled?.(error)) return false;
        // a session that ended is taken in one place, the dialog over the page; a toast for it
        // would sit under that dialog's backdrop
        if (error.reason === 'signed-out') return false;
        if (!inDialog) toast('error', error.message);
        else if (mounted.current) setFailure(error);
        return false;
      } finally {
        // the work may have navigated away from the component that started it
        if (mounted.current) {
          setBusy(false);
          setStillWorking(false);
        }
      }
    },
    [toast, inDialog, refresh],
  );
  return { busy, failure, failed, run, stillWorking, onStillWorking };
}
