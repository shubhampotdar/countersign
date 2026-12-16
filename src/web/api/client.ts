/**
 * Every call to the server goes through `request`. It adds who is acting, sends JSON or a form,
 * and turns every way a call can fail into one `ApiError` whose message can be shown as it is:
 * the server's own explanation, a signed-out session, a cancelled request, an unreachable server,
 * or an answer that is not the JSON the app expects. A 401 from any call is also passed to whoever
 * listens with `onSignedOut`, so a session that ends mid-work is noticed in one place; once the
 * person signs in again, `announceSignedIn` tells whatever failed meanwhile to load again.
 *
 * Every request has a time limit, so nothing waits for ever on a server that never answers. A
 * change that runs out of time may still have been made. One with an idempotency key is then
 * asked about (what became of the key) rather than sent again; any other is said to be unknown,
 * and whatever listens with `onMaybeChanged` loads again, so what is on screen is what the server
 * now holds.
 */
import {
  ACTING_AS_HEADER,
  ConflictReason,
  ErrorBody,
  ErrorCode,
  IDEMPOTENCY_HEADER,
  IDEMPOTENCY_HOURS,
  USER_HEADER,
} from '../../shared/api/common';
import { KeyOutcome } from '../../shared/api/idempotency';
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
  | 'unreadable'
  /** a write with a key whose answer was lost: the server says nothing was written under it */
  | 'not-made'
  /** a write with a key whose answer was lost, and the server could not say what became of it */
  | 'outcome-unknown'
  /**
   * a write with a key whose answer was lost, whose outcome the server knows but whose answer it
   * no longer gives: the person can no longer open what it was made in
   */
  | 'out-of-reach'
  /** someone else is signed in in this browser now: this tab, shown as another person, sends nothing */
  | 'another-person';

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
   * it, a lost answer is asked about (`askOutcome`) rather than the write sent again.
   */
  idempotencyKey?: string;
  /** told when the outcome is not known yet and is being asked for again ("Still saving") */
  onStillWorking?: () => void;
  /**
   * The person asked again: the server is to work it out now (Cache-Control: no-cache), not
   * answer what it remembers of work that stopped a moment ago.
   */
  fresh?: boolean;
  /**
   * A POST that only asks and changes nothing (a merge preview): an answer that cannot be read is
   * a failed read, never "may or may not have gone through"
   */
  onlyAsks?: true;
}

/**
 * A lost answer is asked about at most this many times, and for at most twice the write's own
 * time limit, before the app says it cannot tell: a server that answers nothing is not waited on
 * for minutes behind "Still saving".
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

/** The person a tab shows, by id and name. */
export interface Shown {
  id: string;
  name: string;
}

/** Another person found signed in in this browser while the tab shows `was` (nobody: `nowId` null). */
export interface AnotherPerson {
  was: Shown;
  nowId: string | null;
}

/**
 * The person this tab shows: every change it sends says so (ACTING_AS_HEADER), and every answer
 * is checked against it (USER_HEADER). Null while it shows nobody (signing in, setup).
 */
let shown: Shown | null = null;
/** set once someone else is found signed in: from then on the tab sends nothing */
let leftBehind: AnotherPerson | null = null;
const anotherPersonListeners = new Set<(found: AnotherPerson) => void>();

/** A page loaded afresh: it shows nobody yet, and may send again. */
export function newTab(): void {
  shown = null;
  leftBehind = null;
}

/** The tab shows `person` from now on (null: nobody, while it changes). */
export function showPerson(person: Shown | null): void {
  shown = person;
}

/** The tab's own person is signed in here again: it may send again, as them. */
export function takeUpAgain(): void {
  leftBehind = null;
}

/** Be told, once, when someone else is found signed in, until the returned function is called. */
export function onAnotherPerson(listener: (found: AnotherPerson) => void): () => void {
  anotherPersonListeners.add(listener);
  return () => anotherPersonListeners.delete(listener);
}

const LEFT_BEHIND =
  'Someone else is signed in in this browser now, so nothing more is sent from this page.';

/** This tab is no longer its person's: said once, and the error the request ends with. */
function anotherPerson(nowId: string | null): ApiError {
  if (shown && !leftBehind) {
    leftBehind = { was: shown, nowId };
    for (const listener of anotherPersonListeners) listener(leftBehind);
  }
  return new ApiError(LEFT_BEHIND, 'another-person', 0);
}

/**
 * Who is signed in in this browser now, for the notice of a tab left behind: the one read made
 * after the tab stopped (it changes nothing). Null when nobody is, or the server cannot say.
 */
export async function whoIsHereNow(): Promise<Shown | null> {
  try {
    const res = await fetch('/api/me');
    if (!res.ok) return null;
    const me: unknown = await res.json();
    if (typeof me !== 'object' || me === null) return null;
    const { id, name } = me as Partial<Shown>;
    return typeof id === 'string' && typeof name === 'string' ? { id, name } : null;
  } catch {
    return null;
  }
}

const maybeChangedListeners = new Set<() => void>();

/** Be told when a change ran out of time, so it may or may not have been made. */
export function onMaybeChanged(listener: () => void): () => void {
  maybeChangedListeners.add(listener);
  return () => maybeChangedListeners.delete(listener);
}
const UNREACHABLE = 'The server could not be reached. Check your connection and try again.';
const CUT_OFF =
  'The server’s answer was cut off before all of it arrived. Check your connection and try again.';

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

/**
 * Sends a request and reads its answer with `read`, to the last byte. Reading the body is part of
 * the request: it runs out of the same time, and a failure anywhere from sending to the last byte
 * is said in the same plain words, never as the browser's own.
 */
async function send<T>(
  path: string,
  opts: RequestOptions,
  read: (res: Response) => Promise<T>,
): Promise<T> {
  if (leftBehind) throw new ApiError(LEFT_BEHIND, 'another-person', 0);
  return sendOnce(path, opts, (res) => {
    // an answer for someone else: another tab signed out and in, and this one is not theirs
    const answeredFor = res.headers.get(USER_HEADER);
    if (shown && answeredFor !== null && answeredFor !== shown.id) throw anotherPerson(answeredFor);
    return read(res);
  });
}

async function sendOnce<T>(
  path: string,
  opts: RequestOptions,
  read: (res: Response) => Promise<T>,
): Promise<T> {
  const headers: Record<string, string> = {};
  if (opts.idempotencyKey) headers[IDEMPOTENCY_HEADER] = opts.idempotencyKey;
  if (opts.fresh) headers['cache-control'] = 'no-cache';
  let body: BodyInit | undefined;
  if (opts.form) {
    body = opts.form;
  } else if (opts.body !== undefined) {
    headers['content-type'] = 'application/json';
    body = JSON.stringify(opts.body);
  }
  const method = opts.method ?? (body ? 'POST' : 'GET');
  const changes = method !== 'GET';
  // every request says whose tab it is from, reads and downloads too: the server refuses one from
  // a tab whose person is no longer the one signed in here, so it never acts or answers for another
  if (shown) headers[ACTING_AS_HEADER] = shown.id;
  const limit = limitedSignal(opts.signal, timeLimitOf(opts));
  // the status, once an answer began to arrive: a failure after it is an answer cut off
  let answered: number | null = null;
  const exchange = async (): Promise<T> => {
    const res = await fetch(`/api${path}`, { method, headers, body, signal: limit.signal });
    answered = res.status;
    return read(res);
  };
  try {
    return await Promise.race([exchange(), limit.timedOut]);
  } catch (e) {
    // the app's own words (a refusal read, another person) are already what is said
    if (e instanceof ApiError) throw e;
    if (opts.signal?.aborted) throw new ApiError('The request was cancelled.', 'cancelled', 0);
    if (limit.signal.aborted) {
      if (!changes) throw new ApiError(TOO_SLOW_TO_READ, 'timed-out', 0);
      // with a key, the outcome is asked for again before anything is said or loaded again
      if (opts.idempotencyKey) throw new ApiError(TOO_SLOW_TO_CHANGE, 'timed-out', 0);
      for (const listener of maybeChangedListeners) listener();
      throw new ApiError(TOO_SLOW_TO_CHANGE, 'timed-out', 0);
    }
    if (answered !== null) throw new ApiError(CUT_OFF, 'network', answered);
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

/** The error's `code` in its body (`too_large`, `forbidden`…), to act on without reading its words. */
export function errorCode(error: ApiError): ErrorCode | null {
  if (typeof error.body !== 'object' || error.body === null) return null;
  const parsed = ErrorCode.safeParse((error.body as { code?: unknown }).code);
  return parsed.success ? parsed.data : null;
}

async function failure(res: Response): Promise<ApiError> {
  const read = await readJson(res).catch(() => null);
  const body = read?.json ?? null;
  const explanation = serverExplanation(body);
  const requestId = requestIdOf(res, body);
  const retryAfter = retryAfterOf(res);
  if (ErrorBody.safeParse(body).data?.code === 'signed_in_as_another') {
    return anotherPerson(res.headers.get(USER_HEADER));
  }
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

/**
 * Whether a keyed write's failure is the server's own answer to it: a refusal (4xx) in the API's
 * shape, or the person's session or page ending. Anything else (no answer, none in time, any 5xx,
 * a body that is not the API's or is cut off, the first request with the key still running)
 * cannot tell whether the write was made.
 */
function serversOwnAnswer(e: unknown): boolean {
  if (!(e instanceof ApiError)) return false;
  if (e.reason === 'cancelled' || e.reason === 'signed-out' || e.reason === 'another-person')
    return true;
  if (conflictReason(e) === 'in_progress') return false;
  return e.status >= 400 && e.status < 500 && ErrorBody.safeParse(e.body).success;
}

/**
 * "None" for a key the server still keeps: nothing made under it so far. The request may still be
 * on its way, so it is never "nothing was done"; sending again with the same key is made once.
 */
export const NOT_MADE =
  'This has not gone through so far. You can send it again: it will be made only once.';
/** said for writes of every kind, so it promises nothing about the page: the page says what it kept */
export const CANNOT_TELL =
  'The app cannot tell whether this went through: the server has not said. Check again in a moment before sending it again.';

/**
 * "Cannot tell" for one act, said where it was: names it, and what is still on the page when
 * the person entered something there (`kept`, a sentence); nothing about entered text otherwise.
 */
export function cannotTell(what: string, kept?: string): string {
  return `The app cannot tell whether your ${what} went through: the server has not said.${kept ? ` ${kept}` : ''} Check again in a moment before sending it again.`;
}

/**
 * "None" for a key the server may have let go: it answers as for a key never sent, so whether the
 * write was made cannot be told. The page names the act and where to look (AttemptNotice).
 */
export const MAY_BE_FORGOTTEN =
  'The app could not tell whether this went through: it was sent too long ago for the server to remember. Check what is there now before sending it again.';

/** MAY_BE_FORGOTTEN for one act, said where it was, with what to look at (the file's versions). */
export function mayBeForgotten(what: string, look = 'the file’s versions'): string {
  return `The app could not tell whether your ${what} went through: it was sent too long ago for the server to remember. Please check ${look} before sending it again.`;
}

/** An hour short of the server's keeping time: the client's clock and the server's may differ. */
const KEY_MAY_BE_GONE_MS = (IDEMPOTENCY_HOURS - 1) * 60 * 60 * 1000;

/**
 * What became of a write sent with `key`, as the server keeps it; null when the server could not
 * be asked (no answer, or one the app cannot read).
 */
export async function askOutcome(key: string, signal?: AbortSignal): Promise<KeyOutcome | null> {
  try {
    const answer = await requestOnce<unknown>(`/idempotency/${encodeURIComponent(key)}`, {
      signal,
    });
    const parsed = KeyOutcome.safeParse(answer);
    return parsed.success ? parsed.data : null;
  } catch (e) {
    // a cancelled request, or a session that ended, is for the caller; anything else is "cannot ask"
    if (e instanceof ApiError && ['cancelled', 'signed-out', 'another-person'].includes(e.reason))
      throw e;
    return null;
  }
}

export const SAVED_OUT_OF_REACH = 'This was saved, and you can no longer open it.';
export const REFUSED_OUT_OF_REACH =
  'This did not go through, and you can no longer open what it was for.';

/**
 * A write's answer, from what the server kept of it: its body, or the refusal it was. When the
 * person can no longer open what it was made in, the server keeps only whether it went through:
 * that is said in plain words, never handed on as an empty answer.
 */
function answerOf<T>(outcome: Extract<KeyOutcome, { state: 'done' }>): T {
  const made = outcome.status >= 200 && outcome.status < 300;
  if (!outcome.canOpen) {
    const words = made ? SAVED_OUT_OF_REACH : REFUSED_OUT_OF_REACH;
    throw new ApiError(words, 'out-of-reach', outcome.status);
  }
  if (made) return outcome.body as T;
  throw new ApiError(
    serverExplanation(outcome.body) ?? NOT_MADE,
    'refused',
    outcome.status,
    outcome.body,
  );
}

/**
 * After a write's answer was lost: asks what became of its key, after gaps that grow, until the
 * server says it was done (its answer is the write's) or nothing was written (`not-made`). While
 * it is still running, or the server cannot be asked, the person is told "Still saving"; past
 * `ASK_AGAIN_ROUNDS` or `budgetMs` the app says it cannot tell (`outcome-unknown`).
 */
export async function untilKnown<T>(
  key: string,
  opts: Pick<RequestOptions, 'signal' | 'onStillWorking'> & {
    budgetMs: number;
    /** when the key was first sent (ms): "none" means "not made" only for a key the server still keeps */
    sentAt: number;
  },
): Promise<T> {
  const giveUpAt = Date.now() + opts.budgetMs;
  for (let round = 0; ; round += 1) {
    opts.onStillWorking?.();
    await pause(askAgainGap(round), opts.signal);
    const outcome = await askOutcome(key, opts.signal);
    if (outcome?.state === 'done') return answerOf<T>(outcome);
    if (outcome?.state === 'none') {
      if (Date.now() - opts.sentAt >= KEY_MAY_BE_GONE_MS)
        throw new ApiError(MAY_BE_FORGOTTEN, 'outcome-unknown', 0);
      throw new ApiError(NOT_MADE, 'not-made', 0);
    }
    if (round + 1 >= ASK_AGAIN_ROUNDS || Date.now() >= giveUpAt) {
      throw new ApiError(CANNOT_TELL, 'outcome-unknown', 0);
    }
  }
}

const UNREAD_CHANGE =
  'The server’s answer could not be read, so this may or may not have gone through. The page has been loaded again: check it before trying again.';
const MAY_HAVE_CHANGED =
  'It may or may not have gone through: the page has been loaded again, check it before trying again.';

/**
 * A request without a key. A change whose answer cannot be read (not the server's own success or
 * refusal) may have been made and cannot be asked about: what the page shows is read again before
 * anything is offered to send again, and the words say so. (Out of time, sendOnce already did.)
 */
async function unkeyed<T>(path: string, opts: RequestOptions): Promise<T> {
  try {
    return await requestOnce<T>(path, opts);
  } catch (e) {
    const changes =
      !opts.onlyAsks && (opts.method ?? (opts.body || opts.form ? 'POST' : 'GET')) !== 'GET';
    const ranOut = e instanceof ApiError && e.reason === 'timed-out';
    if (!changes || ranOut || serversOwnAnswer(e) || opts.signal?.aborted) throw e;
    for (const listener of maybeChangedListeners) listener();
    // the server's own words, when it gave them (a failure in the API's shape), come first
    const own = e instanceof ApiError && serverExplanation(e.body) !== null;
    const error = e instanceof ApiError ? e : null;
    throw new ApiError(
      own && error ? `${error.message} ${MAY_HAVE_CHANGED}` : UNREAD_CHANGE,
      'unreadable',
      error?.status ?? 0,
      error?.body ?? null,
      error?.requestId ?? null,
      error?.retryAfterSeconds ?? null,
    );
  }
}

/**
 * Call `/api<path>` and return its JSON. A request with a body defaults to POST. One with an
 * idempotency key whose answer was lost is not sent again: the server is asked what became of
 * the key (`untilKnown`), and the page shows what it says, loading nothing again meanwhile.
 */
export async function request<T = unknown>(path: string, opts: RequestOptions = {}): Promise<T> {
  const key = opts.idempotencyKey;
  if (!key) return unkeyed<T>(path, opts);
  // sent now: the server keeps this send under the key (anew, if it had let an older one go)
  const sentAt = Date.now();
  try {
    return await requestOnce<T>(path, opts);
  } catch (e) {
    if (serversOwnAnswer(e) || opts.signal?.aborted) throw e;
    return untilKnown<T>(key, {
      signal: opts.signal,
      onStillWorking: opts.onStillWorking,
      budgetMs: 2 * timeLimitOf(opts),
      sentAt,
    }).catch((asked: unknown) => {
      // ran out of time and, it turns out, not made: the server's words say what to try instead
      const ranOut = e instanceof ApiError && errorCode(e) === 'timed_out';
      throw ranOut && asked instanceof ApiError && asked.reason === 'not-made' ? e : asked;
    });
  }
}

async function requestOnce<T>(path: string, opts: RequestOptions): Promise<T> {
  return send(path, opts, async (res) => {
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
  });
}

/**
 * The name a download is offered under (Content-Disposition), or null when the answer gives none.
 * The server sends it as `filename*=UTF-8''…`; a plain `filename="…"` is read too.
 */
export function fileNameOf(disposition: string | null): string | null {
  if (!disposition) return null;
  const encoded = /filename\*\s*=\s*UTF-8''([^;]+)/i.exec(disposition)?.[1];
  if (encoded) {
    try {
      return decodeURIComponent(encoded.trim());
    } catch {
      // badly encoded: the plain name, if any, is the next best
    }
  }
  return /filename\s*=\s*"?([^";]+)"?/i.exec(disposition)?.[1]?.trim() ?? null;
}

/** A file to save, as the server names it (`fallback` when it gives no name). */
export async function requestFile(
  path: string,
  fallback: string,
  opts: RequestOptions = {},
): Promise<File> {
  return send(path, opts, async (res) => {
    if (!res.ok) throw await failure(res);
    const blob = await res.blob();
    const name = fileNameOf(res.headers.get('content-disposition')) ?? fallback;
    return new File([blob], name, { type: blob.type });
  });
}

/** Fetch a file the server serves (a sample file, a download). */
export async function requestBlob(path: string, opts: RequestOptions = {}): Promise<Blob> {
  return send(path, opts, async (res) => {
    if (!res.ok) throw await failure(res);
    return res.blob();
  });
}
