/**
 * The pool of engine workers (D12, piscina). Each worker has a heap of
 * WORKER_HEAP_MB (config.ts); a task that runs out of it, or runs past the time limit, is
 * stopped with its worker and answered with a clear error, and a new worker
 * takes its place. Tasks wait in a bounded queue.
 *
 * The workers are shared fairly, between workspaces first and then between people. Piscina is
 * given a task only when a worker is free for it; until then each task waits here in its person's
 * line within its group: the workspace it is for (the person themself in the demo, whose visitors
 * share its workspaces, and for work in no workspace; one group for the server's own work). The
 * group served next is the one that started a task longest ago, and within it the person.
 * No group and no person runs on more than all workers but one at once (one when there is only
 * one), so another workspace's task starts as soon as it comes, however many accounts one member
 * floods theirs from.
 *
 * Each account may have COUNTERSIGN_TASKS_PER_PERSON tasks in at once, its own, whoever invited it.
 * A full queue refuses a group holding its share of it or more (429 with Retry-After) only while
 * another group has work in, and lets the others in, up to twice its size; past that, everyone is
 * answered 503. A server with room refuses nobody's everyday request.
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

/** The line, and group, of tasks run for no person (checks after a commit, deliveries). */
const NO_PERSON = '\u0000server';
/** Past this many times the queue's size, even a group or person with nothing in is refused. */
const IDLE_MOST = 4;

/** The group a task's turn is taken in: its workspace's, or its person's, or the server's. */
function groupOf(person: string | undefined, workspace: string | undefined, demo: boolean): string {
  if (person === undefined) return NO_PERSON;
  return workspace === undefined || demo ? `p:${person}` : `w:${workspace}`;
}

/** Counts by key, a key gone at zero. */
class Counts {
  private readonly counts = new Map<string, number>();
  get(key: string): number {
    return this.counts.get(key) ?? 0;
  }
  add(key: string, n: number): void {
    const now = this.get(key) + n;
    if (now > 0) this.counts.set(key, now);
    else this.counts.delete(key);
  }
  has(key: string): boolean {
    return this.counts.has(key);
  }
  get size(): number {
    return this.counts.size;
  }
}

/** Whose a task is, for its turn: its person's line, within its group. */
interface Owner {
  /** the person, or NO_PERSON */
  line: string;
  group: string;
}

/** A person's line within a group. */
function lineKey({ line, group }: Owner): string {
  return `${group}\u0001${line}`;
}

/** What a task stopped for time is charged, in files parsed (api/index.ts): a comparison's two. */
export const TIMED_OUT_PARSES = 2;

/** A task waiting here for a worker: started when its turn comes, or refused. */
interface Waiting {
  start: () => void;
  refuse: (e: unknown) => void;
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
  /** the same, by account (request-context.ts `person`): each may have tasksPerPerson */
  private readonly byAccount = new Counts();
  /** the same, by line (the person responsible): who has nothing in, for `admit` */
  private readonly byLine = new Counts();
  /** the same, by group */
  private readonly byGroup = new Counts();
  /** tasks given to piscina: each has a worker, or will have the next one free */
  private running = 0;
  /** the same, by person (`p:`, NO_PERSON for the rest) and by group (`g:`) */
  private readonly runningBy = new Counts();
  /** tasks waiting for a worker: one line per person in each group (`lineKey`) */
  private readonly lines = new Map<string, { owner: Owner; queue: Waiting[] }>();
  /**
   * when each person and each group with tasks last had one started (a count of starts, keyed as
   * `runningBy`): the oldest goes next
   */
  private readonly lastStart = new Map<string, number>();
  private starts = 0;
  /** workers one person, or one group, may run on at once: all but one, so another has one */
  private readonly runningMost: number;

  constructor(
    private readonly settings: PoolSettings,
    private readonly log: Logger,
  ) {
    this.runningMost = Math.max(1, settings.workers - 1);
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
    const request = currentRequest();
    // nobody waits for it any more: not started at all
    if (request?.signal.aborted) throw gone();
    // the account that asked, and the person responsible for it as the API worked it out
    const asked = request?.person();
    const person = asked === undefined ? undefined : (request?.line ?? asked);
    const owner: Owner = {
      line: person ?? NO_PERSON,
      group: request?.group ?? groupOf(person, request?.workspace, this.settings.demo),
    };
    // everyone at one address in the demo together: twice what one person may have
    if (
      owner.group.startsWith('a:') &&
      this.byGroup.get(owner.group) >= 2 * this.settings.tasksPerPerson
    )
      throw new HttpError(
        'rate_limited',
        'Files asked for from your network address are already being worked on. Wait for them to finish, then try again.',
        {},
        { retryAfterSeconds: PERSON_RETRY_AFTER_SECONDS },
      );
    this.admit(owner);
    // one account cannot fill the queue for everyone; an account someone invited has its own
    if (asked !== undefined && this.byAccount.get(asked) >= this.settings.tasksPerPerson)
      throw new HttpError(
        'rate_limited',
        'You already have files being worked on. Wait for them to finish, then try again.',
        {},
        { retryAfterSeconds: PERSON_RETRY_AFTER_SECONDS },
      );
    if (asked !== undefined) this.byAccount.add(asked, 1);
    if (person !== undefined) this.byLine.add(person, 1);
    this.byGroup.add(owner.group, 1);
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
      // a worker free for it, in its turn: until then it waits in its person's line
      await this.turn(owner, abort.signal);
      try {
        const envelope = (await this.pool.run(
          { name, args, started: port2 },
          // piscina types its transfer list by the DOM's MessagePort, not node's
          { transferList: [port2] as never, signal: abort.signal },
        )) as Envelope<TaskResult<N>>;
        // whatever the task's outcome, refused or failed included
        if (envelope.parsed) request?.chargeParses?.(envelope.parsed);
        if (envelope.folded) request?.chargeFinds?.(envelope.folded);
        return opened(envelope);
      } finally {
        this.done(owner);
      }
    } catch (e) {
      if (request?.signal.aborted || this.destroyed) throw gone();
      // a task stopped for time, or whose worker stopped (out of memory, say), held a worker and
      // says nothing of what it read: counted as reading both its files
      if (timedOut || this.workerStopped(e)) request?.chargeParses?.(TIMED_OUT_PARSES);
      throw this.explain(e, name, timedOut);
    } finally {
      this.inFlight--;
      if (asked !== undefined) this.byAccount.add(asked, -1);
      if (person !== undefined) this.byLine.add(person, -1);
      this.byGroup.add(owner.group, -1);
      request?.signal.removeEventListener('abort', onGone);
      clearTimeout(timer);
      port1.close();
    }
  }

  /**
   * Refuses a task when the queue is full: 429 to a group holding its share of it or more (the
   * queue split evenly between the groups with tasks, this one among them) while another group
   * has work in, so whoever fills it waits, not whoever comes next; 503 to anyone once it holds
   * twice its size. A group with nothing in, or a person responsible with nothing in, always gets
   * one in: groups and people are whoever is responsible (auth/responsible.ts), so there are only
   * as many as the administrators made.
   */
  private admit({ line, group }: Owner): void {
    // counted here rather than by piscina, whose limit leaves out tasks waiting for a worker to start
    const size = this.settings.workers + this.settings.taskQueue;
    if (this.inFlight < size) return;
    const idle = !this.byGroup.has(group) || (line !== NO_PERSON && !this.byLine.has(line));
    // past four times its size, which only so many people with nothing in could make, nobody
    if (idle && this.inFlight < IDLE_MOST * size) return;
    const groups = this.byGroup.size;
    const othersIn = groups > (this.byGroup.has(group) ? 1 : 0);
    if (othersIn && this.byGroup.get(group) >= size / groups)
      throw new HttpError(
        'rate_limited',
        group.startsWith('w:')
          ? 'The server is busy with files asked for in this workspace. Try again in a moment.'
          : group.startsWith('r:')
            ? 'The server is busy with files asked for by you, or in workspaces and by people you share a turn with. Try again in a moment.'
            : 'The server is busy with files you asked for. Wait for them to finish, then try again.',
        {},
        { retryAfterSeconds: RETRY_AFTER_SECONDS },
      );
    if (idle || this.inFlight >= 2 * size)
      throw new HttpError(
        'unavailable',
        'The server is busy working on other files. Try again in a moment.',
        {},
        { retryAfterSeconds: RETRY_AFTER_SECONDS },
      );
  }

  /** Resolves when a worker is free for a task of `owner`'s and it is their turn. */
  private turn(owner: Owner, signal: AbortSignal): Promise<void> {
    if (this.destroyed) return Promise.reject(gone());
    if (this.running < this.settings.workers && this.lines.size === 0 && this.mayRun(owner)) {
      this.take(owner);
      return Promise.resolve();
    }
    const key = lineKey(owner);
    return new Promise<void>((resolve, reject) => {
      const waiting: Waiting = {
        start: () => {
          signal.removeEventListener('abort', onAbort);
          resolve();
        },
        refuse: (e) => {
          signal.removeEventListener('abort', onAbort);
          reject(e);
        },
      };
      // nobody waits for it any more: out of its line, never started
      const onAbort = (): void => {
        const line = this.lines.get(key);
        const at = line?.queue.indexOf(waiting) ?? -1;
        if (line && at >= 0) {
          line.queue.splice(at, 1);
          if (!line.queue.length) this.lines.delete(key);
        }
        this.forget(owner);
        waiting.refuse(gone());
      };
      signal.addEventListener('abort', onAbort, { once: true });
      const line = this.lines.get(key);
      if (line) line.queue.push(waiting);
      else this.lines.set(key, { owner, queue: [waiting] });
      this.serve();
    });
  }

  private mayRun({ line, group }: Owner): boolean {
    return (
      this.runningBy.get(`p:${line}`) < this.runningMost &&
      this.runningBy.get(`g:${group}`) < this.runningMost
    );
  }

  private take({ line, group }: Owner): void {
    this.running++;
    this.runningBy.add(`p:${line}`, 1);
    this.runningBy.add(`g:${group}`, 1);
    this.starts++;
    this.lastStart.set(`p:${line}`, this.starts);
    this.lastStart.set(`g:${group}`, this.starts);
  }

  /** A task of `owner`'s let go of its worker: the next in turn may have it. */
  private done(owner: Owner): void {
    this.running--;
    this.runningBy.add(`p:${owner.line}`, -1);
    this.runningBy.add(`g:${owner.group}`, -1);
    this.forget(owner);
    this.serve();
  }

  /** A person, or a group, with nothing running or waiting: its last start is forgotten. */
  private forget({ line, group }: Owner): void {
    let lineWaits = false;
    let groupWaits = false;
    for (const { owner } of this.lines.values()) {
      if (owner.line === line) lineWaits = true;
      if (owner.group === group) groupWaits = true;
    }
    if (!lineWaits && !this.runningBy.has(`p:${line}`)) this.lastStart.delete(`p:${line}`);
    if (!groupWaits && !this.runningBy.has(`g:${group}`)) this.lastStart.delete(`g:${group}`);
  }

  /** Of two waiting, whose turn comes first: the group that started one longest ago, then the person. */
  private before(a: Owner, b: Owner): boolean {
    const started = (key: string): number => this.lastStart.get(key) ?? 0;
    const [ga, gb] = [started(`g:${a.group}`), started(`g:${b.group}`)];
    if (ga !== gb) return ga < gb;
    return started(`p:${a.line}`) < started(`p:${b.line}`);
  }

  /** Start waiting tasks while workers are free, each in its turn. */
  private serve(): void {
    while (this.running < this.settings.workers) {
      let next: { key: string; owner: Owner } | undefined;
      for (const [key, { owner }] of this.lines)
        if (this.mayRun(owner) && (next === undefined || this.before(owner, next.owner)))
          next = { key, owner };
      if (next === undefined) return;
      const line = this.lines.get(next.key);
      const waiting = line?.queue.shift();
      if (line && !line.queue.length) this.lines.delete(next.key);
      if (!waiting) continue;
      this.take(next.owner);
      waiting.start();
    }
  }

  /** A task's worker stopped under it: anything the pool throws that is not its own refusal (a task's own errors come back in its envelope). */
  private workerStopped(e: unknown): boolean {
    return !(e instanceof HttpError);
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
    // what waits here for a worker is dropped too
    const waiting = [...this.lines.values()].flatMap((line) => line.queue);
    this.lines.clear();
    for (const w of waiting) w.refuse(gone());
    // piscina rejects what waits and terminates the workers
    await this.pool.destroy();
  }

  /** For tests: tasks waiting here for a worker. */
  get waiting(): number {
    let n = 0;
    for (const line of this.lines.values()) n += line.queue.length;
    return n;
  }

  /** For tests: tasks running or waiting. */
  get tasks(): number {
    return this.inFlight;
  }
}
