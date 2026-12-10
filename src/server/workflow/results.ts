/**
 * Results of engine work kept by the request thread, so a page asked for
 * again is answered without a worker (D13). Every task is a function of its
 * arguments, which name files by content hash, so the arguments are the key
 * and an entry can never go stale. Bounded by bytes; a model's or a diff's
 * JSON is counted exactly.
 *
 * Requests asking for the same result at once share one run. The pool drops
 * a task whose request has gone (work/pool.ts), so a shared run is done for
 * everyone waiting: it is dropped only when the last of them has gone.
 *
 * A failure is remembered too, so a read that met it does not pay for the
 * work again (read-refusals.ts). One that follows from the arguments and the
 * limits (over a limit, out of time at this limit, a file the engine refuses)
 * is kept as a success is: new arguments are new work, and the limits are
 * read at start. One that does not (the engine threw, a worker stopped) is
 * kept for FAILURE_KEPT_MS, and asking again (Cache-Control: no-cache) tries
 * it at once. What is about the moment or the asker (a busy server, a rate
 * limit, a request that went) is not kept at all.
 */
import { HttpError, Refusal } from '../errors';
import type { EngineWork, TaskArgs, TaskName, TaskResult } from '../work/engine-work';
import { ByteLru } from '../work/lru';
import { asRequest, currentRequest } from '../work/request-context';

/** Who waits for one shared run: gone when each of them has gone, never while one cannot go. */
class Waiting {
  private readonly gone = new AbortController();
  private left = 0;
  /** someone without a request (background work) waits for it to the end */
  private held = false;

  get signal(): AbortSignal {
    return this.gone.signal;
  }

  join(signal: AbortSignal | undefined): void {
    if (!signal) {
      this.held = true;
      return;
    }
    if (signal.aborted) return;
    this.left++;
    signal.addEventListener(
      'abort',
      () => {
        this.left--;
        if (this.left === 0 && !this.held) this.gone.abort();
      },
      { once: true },
    );
  }
}

/** How long a failure that may not happen again is remembered. */
export const FAILURE_KEPT_MS = 60_000;
/** How many failures are remembered at most; the oldest goes first. */
const FAILURES_KEPT = 10_000;

/** Whether a task's failure follows from its arguments and the limits; undefined: not kept. */
function lasting(error: unknown): boolean | undefined {
  if (error instanceof Refusal) return true;
  if (error instanceof HttpError) return error.code === 'too_large' ? true : undefined;
  return false;
}

/** What is known of a task without running it. */
export type Known<T> = { ok: true; value: T } | { ok: false; error: unknown } | undefined;

export class Results {
  private readonly cache: ByteLru<unknown>;
  private readonly waiting = new Map<string, Waiting>();
  private readonly failed = new Map<string, { error: unknown; until: number }>();

  constructor(
    private readonly engine: EngineWork,
    budget: number,
  ) {
    this.cache = new ByteLru(budget);
  }

  /** The failure remembered for `key`, if it still stands for this request. */
  private failure(key: string): { error: unknown } | undefined {
    const known = this.failed.get(key);
    if (!known) return undefined;
    const retry = known.until !== Infinity && currentRequest()?.askingAgain;
    if (known.until > Date.now() && !retry) return known;
    this.failed.delete(key);
    return undefined;
  }

  private remember(key: string, error: unknown): void {
    const kept = lasting(error);
    if (kept === undefined) return;
    this.failed.delete(key);
    this.failed.set(key, { error, until: kept ? Infinity : Date.now() + FAILURE_KEPT_MS });
    for (const oldest of this.failed.keys()) {
      if (this.failed.size <= FAILURES_KEPT) break;
      this.failed.delete(oldest);
    }
  }

  /** What is known of a task now, without running it or waiting for a run. */
  known<N extends TaskName>(name: N, args: TaskArgs<N>): Known<TaskResult<N>> {
    const key = `${name}:${JSON.stringify(args)}`;
    if (this.cache.has(key)) return { ok: true, value: this.cache.get(key) as TaskResult<N> };
    const failure = this.failure(key);
    return failure ? { ok: false, error: failure.error } : undefined;
  }

  /**
   * A task's result, computed once while it stays cached; callers at the same
   * moment share it. A failure remembered for it is given again (above).
   */
  of<N extends TaskName>(name: N, args: TaskArgs<N>): Promise<TaskResult<N>> {
    const key = `${name}:${JSON.stringify(args)}`;
    const failure = this.cache.has(key) ? undefined : this.failure(key);
    if (failure) return Promise.reject(failure.error);
    const request = currentRequest();
    this.waiting.get(key)?.join(request?.signal);
    return this.cache.getOrCompute(key, () => {
      const waiting = new Waiting();
      waiting.join(request?.signal);
      this.waiting.set(key, waiting);
      const run = (): Promise<TaskResult<N>> => this.engine.run(name, args);
      // counted against whoever asked first; dropped only when nobody waits
      const started = request
        ? asRequest({ person: request.person, signal: waiting.signal }, run)
        : run();
      return started
        .catch((error: unknown) => {
          // a run dropped because everyone waiting went says nothing about the work
          if (!waiting.signal.aborted) this.remember(key, error);
          throw error;
        })
        .finally(() => this.waiting.delete(key));
    }) as Promise<TaskResult<N>>;
  }

  /** The bytes held now. */
  get bytes(): number {
    return this.cache.bytes;
  }
}
