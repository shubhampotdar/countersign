/**
 * How the web app talks to the server: a JSON fetch helper that sends the
 * acting user, the `useApi` hook that loads a GET endpoint into a component,
 * and the acting user itself (the demo has no sign-in; the server reads who is
 * acting from the `x-user-id` header).
 */
import { useCallback, useEffect, useState } from 'react';

const USER_STORAGE_KEY = 'countersign.user';
/** Who the demo acts as until someone else is chosen: the analyst who builds the model. */
const DEFAULT_USER = 'priya';

function readStoredUser(): string {
  try {
    return localStorage.getItem(USER_STORAGE_KEY) ?? DEFAULT_USER;
  } catch {
    // storage can be unavailable (private browsing, blocked cookies); the default still works
    return DEFAULT_USER;
  }
}

let currentUser = readStoredUser();

export function getUser(): string {
  return currentUser;
}

export function setUser(id: string): void {
  currentUser = id;
  try {
    localStorage.setItem(USER_STORAGE_KEY, id);
  } catch {
    // not remembered across reloads, but this session still acts as `id`
  }
}

/** A response with an error status; `body` is the parsed JSON the server sent with it. */
export class ApiError extends Error {
  constructor(
    message: string,
    readonly status: number,
    readonly body: unknown,
  ) {
    super(message);
    this.name = 'ApiError';
  }
}

/** The message to show for anything a request (or other async work) threw. */
export function errorMessage(e: unknown): string {
  return e instanceof Error ? e.message : String(e);
}

function isAbort(e: unknown): boolean {
  return e instanceof DOMException && e.name === 'AbortError';
}

function serverMessage(body: unknown): string | null {
  if (typeof body === 'object' && body !== null && 'error' in body) {
    const { error } = body;
    if (typeof error === 'string') return error;
  }
  return null;
}

export interface RequestOptions {
  method?: 'GET' | 'POST' | 'PUT' | 'PATCH' | 'DELETE';
  /** sent as JSON */
  body?: unknown;
  /** sent as multipart form data (file uploads) */
  form?: FormData;
  signal?: AbortSignal;
}

/** Call `/api<path>` and return its JSON. Requests with a body default to POST. */
export async function api<T = unknown>(path: string, opts: RequestOptions = {}): Promise<T> {
  const headers: Record<string, string> = { 'x-user-id': currentUser };
  let body: BodyInit | undefined;
  if (opts.form) {
    body = opts.form;
  } else if (opts.body !== undefined) {
    headers['content-type'] = 'application/json';
    body = JSON.stringify(opts.body);
  }
  const res = await fetch(`/api${path}`, {
    method: opts.method ?? (body ? 'POST' : 'GET'),
    headers,
    body,
    signal: opts.signal,
  });
  const text = await res.text();
  const data: unknown = text ? JSON.parse(text) : null;
  if (!res.ok) throw new ApiError(serverMessage(data) ?? res.statusText, res.status, data);
  return data as T;
}

/** Fetch a file the server serves (a demo file, a download) as a `File`. */
export async function fetchFile(path: string, name: string): Promise<File> {
  const res = await fetch(`/api${path}`, { headers: { 'x-user-id': currentUser } });
  if (!res.ok) throw new ApiError(res.statusText, res.status, null);
  return new File([await res.blob()], name);
}

export interface ApiState<T> {
  /** the last response; kept while a reload is in flight so the page does not flash */
  data: T | null;
  error: string | null;
  loading: boolean;
  /** load the same path again */
  reload: () => void;
}

/**
 * Load a GET endpoint and keep its response. A new `path` loads again (null
 * loads nothing); a request that a newer one replaced is aborted, so a slow
 * response never overwrites a newer one.
 */
export function useApi<T>(path: string | null): ApiState<T> {
  const [data, setData] = useState<T | null>(null);
  const [error, setError] = useState<string | null>(null);
  /** bumped by reload, so the same path is requested again */
  const [generation, setGeneration] = useState(0);
  /** the request the current data or error answers */
  const [settled, setSettled] = useState<{ path: string; generation: number } | null>(null);

  useEffect(() => {
    if (path === null) return;
    const controller = new AbortController();
    api<T>(path, { signal: controller.signal })
      .then((result) => {
        if (controller.signal.aborted) return;
        setData(result);
        setError(null);
        setSettled({ path, generation });
      })
      .catch((e: unknown) => {
        if (controller.signal.aborted || isAbort(e)) return;
        setError(errorMessage(e));
        setSettled({ path, generation });
      });
    return () => controller.abort();
  }, [path, generation]);

  const reload = useCallback(() => setGeneration((n) => n + 1), []);
  // loading from the first render with a new path, not one render later when the request starts
  const loading = path !== null && (settled?.path !== path || settled.generation !== generation);
  return { data, error, loading, reload };
}

export function downloadUrl(versionId: number): string {
  return `/api/versions/${versionId}/download`;
}
