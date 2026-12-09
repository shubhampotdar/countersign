/**
 * Every call to the server goes through `request`. It adds who is acting, sends JSON or a form,
 * and turns every way a call can fail into one `ApiError` whose message can be shown as it is:
 * the server's own explanation, a signed-out session, a cancelled request, an unreachable server,
 * or an answer that is not the JSON the app expects.
 */
import { identityHeaders } from './identity';

export type FailureReason =
  /** the server refused with an explanation (`{ error }`), kept in the message */
  | 'refused'
  /** 401: the session ended; the person has to sign in again */
  | 'signed-out'
  /** the request was aborted, usually because the page that made it went away */
  | 'cancelled'
  /** no answer at all: offline, or the server is down */
  | 'network'
  /** an answer the app cannot read: an HTML error page from a proxy, or broken JSON */
  | 'unreadable';

export class ApiError extends Error {
  constructor(
    message: string,
    readonly reason: FailureReason,
    /** HTTP status; 0 when there was no answer */
    readonly status: number,
    /** the parsed JSON error body, for the few callers that read details from it */
    readonly body: unknown = null,
  ) {
    super(message);
    this.name = 'ApiError';
  }
}

export interface RequestOptions {
  method?: 'GET' | 'POST' | 'PUT' | 'PATCH' | 'DELETE';
  /** sent as JSON */
  body?: unknown;
  /** sent as multipart form data (file uploads) */
  form?: FormData;
  signal?: AbortSignal;
}

const SIGNED_OUT = 'Your session has ended. Sign in again to continue.';
const UNREACHABLE = 'The server could not be reached. Check your connection and try again.';

/** The text to show for anything a request, or other async work, threw. */
export function errorMessage(e: unknown): string {
  return e instanceof Error ? e.message : String(e);
}

/** Any thrown value as an ApiError, so every failure is handled in one shape. */
export function toApiError(e: unknown): ApiError {
  return e instanceof ApiError ? e : new ApiError(errorMessage(e), 'unreadable', 0);
}

/** True for a request that was abandoned on purpose, which is not worth telling anyone about. */
export function isCancelled(e: unknown): boolean {
  return (
    (e instanceof ApiError && e.reason === 'cancelled') ||
    (e instanceof DOMException && e.name === 'AbortError')
  );
}

function serverExplanation(body: unknown): string | null {
  if (typeof body === 'object' && body !== null && 'error' in body) {
    const { error } = body;
    if (typeof error === 'string' && error) return error;
  }
  return null;
}

async function send(path: string, opts: RequestOptions): Promise<Response> {
  const headers: Record<string, string> = { ...identityHeaders() };
  let body: BodyInit | undefined;
  if (opts.form) {
    body = opts.form;
  } else if (opts.body !== undefined) {
    headers['content-type'] = 'application/json';
    body = JSON.stringify(opts.body);
  }
  try {
    return await fetch(`/api${path}`, {
      method: opts.method ?? (body ? 'POST' : 'GET'),
      headers,
      body,
      signal: opts.signal,
    });
  } catch {
    if (opts.signal?.aborted) throw new ApiError('The request was cancelled.', 'cancelled', 0);
    throw new ApiError(UNREACHABLE, 'network', 0);
  }
}

/** The JSON of a response, or null when it has none or is not JSON. */
async function readJson(res: Response): Promise<{ json: unknown } | null> {
  const text = await res.text();
  if (!text) return { json: null };
  try {
    return { json: JSON.parse(text) };
  } catch {
    return null;
  }
}

async function failure(res: Response): Promise<ApiError> {
  if (res.status === 401) return new ApiError(SIGNED_OUT, 'signed-out', 401);
  const read = await readJson(res).catch(() => null);
  const explanation = read ? serverExplanation(read.json) : null;
  if (explanation) return new ApiError(explanation, 'refused', res.status, read?.json);
  return new ApiError(
    `The server could not complete this (${res.status} ${res.statusText}). Try again in a moment.`,
    'unreadable',
    res.status,
  );
}

/** Call `/api<path>` and return its JSON. A request with a body defaults to POST. */
export async function request<T = unknown>(path: string, opts: RequestOptions = {}): Promise<T> {
  const res = await send(path, opts);
  if (!res.ok) throw await failure(res);
  const read = await readJson(res);
  if (!read) {
    throw new ApiError(
      'The server sent an answer the app could not read.',
      'unreadable',
      res.status,
    );
  }
  // the response's shape is the server's contract for this path
  return read.json as T;
}

/** Fetch a file the server serves (a sample file, a download) as a `File` named `name`. */
export async function requestFile(path: string, name: string): Promise<File> {
  const res = await send(path, {});
  if (!res.ok) throw await failure(res);
  return new File([await res.blob()], name);
}

export function downloadUrl(versionId: number): string {
  return `/api/versions/${versionId}/download`;
}
