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
 */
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

export class Results {
  private readonly cache: ByteLru<unknown>;
  private readonly waiting = new Map<string, Waiting>();

  constructor(
    private readonly engine: EngineWork,
    budget: number,
  ) {
    this.cache = new ByteLru(budget);
  }

  /** A task's result, computed once while it stays cached; callers at the same moment share it. */
  of<N extends TaskName>(name: N, args: TaskArgs<N>): Promise<TaskResult<N>> {
    const key = `${name}:${JSON.stringify(args)}`;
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
      return started.finally(() => this.waiting.delete(key));
    }) as Promise<TaskResult<N>>;
  }

  /** The bytes held now. */
  get bytes(): number {
    return this.cache.bytes;
  }
}
