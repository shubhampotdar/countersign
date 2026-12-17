/**
 * The pool of engine workers (D12, piscina). Each worker has a heap of
 * WORKER_HEAP_MB (config.ts); a task that runs out of it, or runs past the time limit, is
 * stopped with its worker and answered with a clear error, and a new worker
 * takes its place. Tasks wait in a bounded queue; when it is full the server
 * answers 503 with Retry-After.
 */
import { existsSync } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { MessageChannel } from 'node:worker_threads';
import { Piscina } from 'piscina';
import { HttpError } from '../errors';
import type { Logger } from '../log';
import {
  type EngineWork,
  opened,
  type TaskArgs,
  type TaskName,
  type TaskResult,
} from './engine-work';
import type { Envelope, WorkerSettings } from './protocol';
import { currentRequest } from './request-context';

/** A task dropped because its request went away, or the server is stopping. */
/**
 * A task stopped after the time one task may take. Unlike a limit on files,
 * this depends on the machine: on a busy server the same work can run out of
 * time once and finish the next, so the words offer asking again.
 */
export function ranOutOfTime(seconds: number): HttpError {
  return new HttpError(
    'timed_out',
    `This ran out of time: the server stops any one task after ${seconds} seconds, and it may have been busy. Ask again to try again. If it keeps running out of time, try a smaller file, or ask the administrator to raise COUNTERSIGN_TASK_SECONDS.`,
  );
}

function gone(): HttpError {
  return new HttpError('unavailable', 'The request was cancelled before the work was done.');
}

export interface PoolSettings extends WorkerSettings {
  workers: number;
  /** each worker's heap, in megabytes: WORKER_HEAP_MB but in the test that runs one out */
  heapMb: number;
  taskTimeoutMs: number;
  taskQueue: number;
  /** tasks one person may have running or waiting at once */
  tasksPerPerson: number;
}

/** How long a client is asked to wait when the queue is full. */
const RETRY_AFTER_SECONDS = 10;
/**
 * How long one person is asked to wait when they have too many tasks running: about what one
 * task takes, so a page asking for several windows at once tries again soon.
 */
const PERSON_RETRY_AFTER_SECONDS = 2;

/** The worker's module: built JavaScript in production, TypeScript through tsx in development. */
function workerFile(): { filename: string; execArgv: string[] } {
  const here = path.dirname(fileURLToPath(import.meta.url));
  const built = path.join(here, 'worker.js');
  if (existsSync(built)) return { filename: built, execArgv: [] };
  return { filename: path.join(here, 'worker.ts'), execArgv: ['--import', 'tsx'] };
}

export class EnginePool implements EngineWork {
  private readonly pool: Piscina;
  private closed = false;
  private destroyed = false;
  /** tasks submitted and not finished: running, or waiting in the queue */
  private inFlight = 0;
  /** the same, by person (request-context.ts) */
  private readonly byPerson = new Map<string, number>();

  constructor(
    private readonly settings: PoolSettings,
    private readonly log: Logger,
  ) {
    const { filename, execArgv } = workerFile();
    const workerData: WorkerSettings = {
      blobDir: settings.blobDir,
      limits: settings.limits,
      modelCacheBytes: settings.modelCacheBytes,
      demo: settings.demo,
    };
    this.pool = new Piscina({
      filename,
      execArgv,
      workerData,
      minThreads: settings.workers,
      maxThreads: settings.workers,
      // workers keep their caches; they are only replaced when one is stopped
      idleTimeout: Number.POSITIVE_INFINITY,
      resourceLimits: { maxOldGenerationSizeMb: settings.heapMb },
    });
  }

  async run<N extends TaskName>(name: N, args: TaskArgs<N>): Promise<TaskResult<N>> {
    // counted here rather than by piscina, whose limit leaves out tasks waiting for a worker to start
    if (this.inFlight >= this.settings.workers + this.settings.taskQueue)
      throw new HttpError(
        'unavailable',
        'The server is busy working on other files. Try again in a moment.',
        {},
        { retryAfterSeconds: RETRY_AFTER_SECONDS },
      );
    const request = currentRequest();
    // nobody waits for it any more: not started at all
    if (request?.signal.aborted) throw gone();
    const person = request?.person();
    const theirs = person === undefined ? 0 : (this.byPerson.get(person) ?? 0);
    // one person cannot fill the queue for everyone
    if (person !== undefined && theirs >= this.settings.tasksPerPerson)
      throw new HttpError(
        'rate_limited',
        'You already have files being worked on. Wait for them to finish, then try again.',
        {},
        { retryAfterSeconds: PERSON_RETRY_AFTER_SECONDS },
      );
    if (person !== undefined) this.byPerson.set(person, theirs + 1);
    this.inFlight++;
    const { port1, port2 } = new MessageChannel();
    const abort = new AbortController();
    // the request's connection closed: drop the task if it waits, stop its worker if it runs
    const onGone = (): void => abort.abort();
    request?.signal.addEventListener('abort', onGone, { once: true });
    let timer: NodeJS.Timeout | undefined;
    let timedOut = false;
    port1.once('message', () => {
      timer = setTimeout(() => {
        timedOut = true;
        abort.abort();
      }, this.settings.taskTimeoutMs);
    });
    try {
      const envelope = (await this.pool.run(
        { name, args, started: port2 },
        // piscina types its transfer list by the DOM's MessagePort, not node's
        { transferList: [port2] as never, signal: abort.signal },
      )) as Envelope<TaskResult<N>>;
      return opened(envelope);
    } catch (e) {
      if (request?.signal.aborted || this.destroyed) throw gone();
      throw this.explain(e, name, timedOut);
    } finally {
      this.inFlight--;
      if (person !== undefined) {
        const left = (this.byPerson.get(person) ?? 1) - 1;
        if (left) this.byPerson.set(person, left);
        else this.byPerson.delete(person);
      }
      request?.signal.removeEventListener('abort', onGone);
      clearTimeout(timer);
      port1.close();
    }
  }

  /** The pool's own failures, in words for the person waiting; anything else as it is. */
  private explain(e: unknown, task: string, timedOut: boolean): unknown {
    if (e instanceof HttpError) return e;
    const code = (e as { code?: unknown } | null)?.code;
    if (timedOut) {
      const seconds = Math.round(this.settings.taskTimeoutMs / 1000);
      this.log.warn('An engine task ran out of time and was stopped', { task, seconds });
      return ranOutOfTime(seconds);
    }
    if (code === 'ERR_WORKER_OUT_OF_MEMORY') {
      this.log.warn('An engine task ran out of memory and was stopped', { task });
      return new HttpError(
        'too_large',
        `This file needed more memory than the server gives one task (${this.settings.heapMb.toLocaleString('en-US')} MB). Try a smaller file, or ask the administrator to lower the limits on files.`,
      );
    }
    return e;
  }

  ready(): boolean {
    return !this.closed && this.pool.threads.length > 0;
  }

  async close(): Promise<void> {
    if (this.closed) return;
    this.closed = true;
    await this.pool.close();
  }

  /** At the shutdown deadline: drop what waits, stop what runs, end the workers. */
  async destroy(): Promise<void> {
    if (this.destroyed) return;
    this.destroyed = true;
    this.closed = true;
    // piscina rejects what waits and terminates the workers
    await this.pool.destroy();
  }

  /** For tests: tasks running or waiting. */
  get tasks(): number {
    return this.inFlight;
  }
}
