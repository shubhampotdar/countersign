/**
 * Every call to the server goes through `request`. It adds who is acting, sends JSON or a form,
 * and turns every way a call can fail into one `ApiError` whose message can be shown as it is:
 * the server's own explanation, a signed-out session, a cancelled request, an unreachable server,
 * or an answer that is not the JSON the app expects. A 401 from any call is also passed to whoever
 * listens with `onSignedOut`, so a session that ends mid-work is noticed in one place; once the
 * person signs in again, `announceSignedIn` tells whatever failed meanwhile to load again.
 *
 * Every request has a time limit, so nothing waits for ever on a server that never answers. A
 * change that runs out of time may still have been made: the person is told so, and whatever
 * listens with `onMaybeChanged` loads again, so what is on screen is what the server now holds.
 */
import { ConflictReason, IDEMPOTENCY_HEADER } from '../../shared/api/common';
import { askAgainGap } from './useAskAgain';

export type FailureReason =
  /** the server refused with an explanation (`{ error }`), kept in the message */
  | 'refused'
  /** 401: the session ended; the person has to sign in again */
  | 'signed-out'
  /** the request was aborted, usually because the page that made it went away */
  | 'cancelled'
  /** no answer at all: offline, or the server is down */
  | 'network'
  /** no answer within the request's time limit; a change may still have been made */
  | 'timed-out'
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
    /** the server's id for the request, to quote when reporting a problem; null without an answer */
    readonly requestId: string | null = null,
    /** from Retry-After: how long the server asks to be left alone before trying again */
    readonly retryAfterSeconds: number | null = null,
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
  /** how long to wait for an answer; by default `READ_TIME_LIMIT_MS` or `WRITE_TIME_LIMIT_MS` */
  timeLimitMs?: number;
  /**
   * For a request that stores a version or merges: one key per attempt the person started. With
   * it, a lost answer is asked for again with the same key, which gets the first outcome.
   */
  idempotencyKey?: string;
  /** told when the outcome is not known yet and is being asked for again ("Still saving") */
  onStillWorking?: () => void;
}

/**
 * A request with a key is asked again at most this many times, and for at most twice its own
 * time limit, before the app says it does not know: a server that answers nothing is not waited
 * on for minutes behind "Still saving".
 */
export const ASK_AGAIN_ROUNDS = 6;

/** How long one request waits for its answer. */
function timeLimitOf(opts: RequestOptions): number {
  const changes =
    (opts.method ?? (opts.body !== undefined || opts.form ? 'POST' : 'GET')) !== 'GET';
  return (
    opts.timeLimitMs ??
    (opts.form ? LONG_TIME_LIMIT_MS : changes ? WRITE_TIME_LIMIT_MS : READ_TIME_LIMIT_MS)
  );
}

/** Loading what a page shows. */
export const READ_TIME_LIMIT_MS = 30_000;
/** A change: saving, reviewing, closing. */
export const WRITE_TIME_LIMIT_MS = 60_000;
/** Work that is slow by nature: uploading a file, merging a workbook. */
export const LONG_TIME_LIMIT_MS = 10 * 60_000;

const SIGNED_OUT = 'Your session has ended. Sign in again to continue.';

type SignedOutListener = (error: ApiError) => void;
const signedOutListeners = new Set<SignedOutListener>();

/** Be told of every 401 answer, until the returned function is called. */
export function onSignedOut(listener: SignedOutListener): () => void {
  signedOutListeners.add(listener);
  return () => signedOutListeners.delete(listener);
}

const signedInListeners = new Set<() => void>();

/** Be told when someone signs in, until the returned function is called. */
export function onSignedIn(listener: () => void): () => void {
  signedInListeners.add(listener);
  return () => signedInListeners.delete(listener);
}

/** Someone has just signed in: what was refused for want of a session can be asked for again. */
export function announceSignedIn(): void {
  for (const listener of signedInListeners) listener();
}

const maybeChangedListeners = new Set<() => void>();

/** Be told when a change ran out of time, so it may or may not have been made. */
export function onMaybeChanged(listener: () => void): () => void {
  maybeChangedListeners.add(listener);
  return () => maybeChangedListeners.delete(listener);
}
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

const TOO_SLOW_TO_READ = 'The server took too long to answer. Try again in a moment.';
const TOO_SLOW_TO_CHANGE =
  'The server took too long to answer, so this may or may not have gone through. The page has been loaded again: check it before trying again.';

/** A request's own abort signal: the caller's, and the time limit's. */
function limitedSignal(caller: AbortSignal | undefined, ms: number) {
  const controller = new AbortController();
  const stop = (): void => controller.abort();
  caller?.addEventListener('abort', stop);
  let timer: ReturnType<typeof setTimeout> | undefined;
  // rejects when the time is up, even if fetch ignores the abort
  const timedOut = new Promise<never>((_, reject) => {
    timer = setTimeout(() => {
      stop();
      reject(new Error('time limit'));
    }, ms);
  });
  const done = (): void => {
    clearTimeout(timer);
    caller?.removeEventListener('abort', stop);
  };
  return { signal: controller.signal, timedOut, done };
}

async function send(path: string, opts: RequestOptions): Promise<Response> {
  const headers: Record<string, string> = {};
  if (opts.idempotencyKey) headers[IDEMPOTENCY_HEADER] = opts.idempotencyKey;
  let body: BodyInit | undefined;
  if (opts.form) {
    body = opts.form;
  } else if (opts.body !== undefined) {
    headers['content-type'] = 'application/json';
    body = JSON.stringify(opts.body);
  }
  const method = opts.method ?? (body ? 'POST' : 'GET');
  const changes = method !== 'GET';
  const limit = limitedSignal(opts.signal, timeLimitOf(opts));
  try {
    return await Promise.race([
      fetch(`/api${path}`, { method, headers, body, signal: limit.signal }),
      limit.timedOut,
    ]);
  } catch {
    if (opts.signal?.aborted) throw new ApiError('The request was cancelled.', 'cancelled', 0);
    if (limit.signal.aborted) {
      if (!changes) throw new ApiError(TOO_SLOW_TO_READ, 'timed-out', 0);
      // with a key, the outcome is asked for again before anything is said or loaded again
      if (opts.idempotencyKey) throw new ApiError(TOO_SLOW_TO_CHANGE, 'timed-out', 0);
      for (const listener of maybeChangedListeners) listener();
      throw new ApiError(TOO_SLOW_TO_CHANGE, 'timed-out', 0);
    }
    throw new ApiError(UNREACHABLE, 'network', 0);
  } finally {
    limit.done();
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

function requestIdOf(res: Response, body: unknown): string | null {
  if (typeof body === 'object' && body !== null && 'requestId' in body) {
    const { requestId } = body;
    if (typeof requestId === 'string' && requestId) return requestId;
  }
  return res.headers.get('x-request-id');
}

/** Retry-After in seconds; null when it is missing, or a date rather than a number of seconds. */
function retryAfterOf(res: Response): number | null {
  const value = res.headers.get('retry-after');
  if (value === null || !/^\d+$/.test(value.trim())) return null;
  return Number(value);
}

/** "in 30 seconds", "in 3 minutes": rounded up, so trying then is never too soon. */
function waitText(seconds: number): string {
  if (seconds < 60) return `in ${seconds} second${seconds === 1 ? '' : 's'}`;
  const minutes = Math.ceil(seconds / 60);
  return `in ${minutes} minute${minutes === 1 ? '' : 's'}`;
}

/**
 * Words for an answer that has no explanation of its own, such as a proxy's error page, for the
 * statuses a person can act on; null for any other.
 */
function plainWords(status: number, retryAfter: number | null): string | null {
  const when = retryAfter === null ? 'in a moment' : waitText(retryAfter);
  switch (status) {
    case 413:
      return 'This is more than the server accepts at once. A smaller file, or fewer changes at a time, will go through.';
    case 421:
      return 'This server does not answer to the address the app was opened at. Open it at the address your administrator gave you.';
    case 429:
      return `Too many requests for now. Try again ${when}.`;
    case 503:
      return `The server is busy. Try again ${when}.`;
    default:
      return null;
  }
}

/** Which conflict a 409 is (`reason` in its body), to act on without reading its words. */
export function conflictReason(error: ApiError): ConflictReason | null {
  if (error.status !== 409 || typeof error.body !== 'object' || error.body === null) return null;
  const parsed = ConflictReason.safeParse((error.body as { reason?: unknown }).reason);
  return parsed.success ? parsed.data : null;
}

async function failure(res: Response): Promise<ApiError> {
  const read = await readJson(res).catch(() => null);
  const body = read?.json ?? null;
  const explanation = serverExplanation(body);
  const requestId = requestIdOf(res, body);
  const retryAfter = retryAfterOf(res);
  if (res.status === 401) {
    // a wrong password is a 401 with its own explanation; a lapsed session may have none
    const error = new ApiError(explanation ?? SIGNED_OUT, 'signed-out', 401, body, requestId);
    for (const listener of signedOutListeners) listener(error);
    return error;
  }
  if (explanation) {
    return new ApiError(explanation, 'refused', res.status, body, requestId, retryAfter);
  }
  const words = plainWords(res.status, retryAfter);
  if (words) return new ApiError(words, 'refused', res.status, body, requestId, retryAfter);
  return new ApiError(
    `The server could not complete this (${res.status} ${res.statusText}). Try again in a moment.`,
    'unreadable',
    res.status,
    body,
    requestId,
    retryAfter,
  );
}

/** A pause before asking again, cut short if the request is cancelled. */
function pause(ms: number, signal: AbortSignal | undefined): Promise<void> {
  return new Promise((resolve, reject) => {
    const timer = setTimeout(resolve, ms);
    signal?.addEventListener('abort', () => {
      clearTimeout(timer);
      reject(new ApiError('The request was cancelled.', 'cancelled', 0));
    });
  });
}

/** The outcome is not known: no answer came, or the first request with the key is still running. */
const outcomeUnknown = (e: unknown): boolean =>
  e instanceof ApiError &&
  (e.reason === 'timed-out' || e.reason === 'network' || conflictReason(e) === 'in_progress');

/**
 * Call `/api<path>` and return its JSON. A request with a body defaults to POST. One with an
 * idempotency key whose outcome is not known is asked again with the same key, after gaps that
 * grow, until the server gives its outcome; past `ASK_AGAIN_ROUNDS` the app says it does not
 * know, and pages load again to show what is there.
 */
export async function request<T = unknown>(path: string, opts: RequestOptions = {}): Promise<T> {
  if (!opts.idempotencyKey) return requestOnce<T>(path, opts);
  const giveUpAt = Date.now() + 2 * timeLimitOf(opts);
  for (let round = 0; ; round += 1) {
    try {
      return await requestOnce<T>(path, opts);
    } catch (e) {
      if (!outcomeUnknown(e) || opts.signal?.aborted) throw e;
      if (round >= ASK_AGAIN_ROUNDS || Date.now() >= giveUpAt) {
        for (const listener of maybeChangedListeners) listener();
        throw new ApiError(TOO_SLOW_TO_CHANGE, 'timed-out', 0);
      }
      opts.onStillWorking?.();
      await pause(askAgainGap(round), opts.signal);
    }
  }
}

async function requestOnce<T>(path: string, opts: RequestOptions): Promise<T> {
  const res = await send(path, opts);
  if (!res.ok) throw await failure(res);
  const read = await readJson(res);
  if (!read) {
    throw new ApiError(
      'The server sent an answer the app could not read.',
      'unreadable',
      res.status,
      null,
      res.headers.get('x-request-id'),
    );
  }
  // the response's shape is the server's contract for this path
  return read.json as T;
}

/** Fetch a file the server serves (a sample file, a download). */
export async function requestBlob(path: string, opts: RequestOptions = {}): Promise<Blob> {
  const res = await send(path, opts);
  if (!res.ok) throw await failure(res);
  return res.blob();
}
