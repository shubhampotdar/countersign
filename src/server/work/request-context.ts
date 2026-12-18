/**
 * Which request engine work is done for, without passing it through every
 * workflow: who asked (an account, or an address without one), and a signal
 * that fires when the request's connection closes before its answer is sent.
 * The pool uses it to cap one person's tasks and to drop work nobody waits for.
 *
 * A write's commit is its outcome (docs/architecture.md):
 * - its last transaction calls `settle` with what it wrote, and the route
 *   works out its answer, the success on the audit log and the answer kept
 *   for an Idempotency-Key in that same transaction;
 * - once it has started writing, a client that goes away aborts nothing;
 * - what follows the commit runs through `afterCommit`, which cannot change
 *   the answer.
 */
import { AsyncLocalStorage } from 'node:async_hooks';
import type { NextFunction, Request, Response } from 'express';
import { errorFields } from '../log';

export interface RequestContext {
  /** read when a task starts: the account is known only once the request is signed in */
  person(): string;
  /**
   * the workspace what was asked for is in, as the route's permission found it (route.ts): the
   * engine's workers are shared between workspaces before people, so accounts one member makes
   * in their own workspace share its turn. Absent for work in no workspace
   */
  workspace?: string;
  /**
   * whose work this is for the engine's turns and its queue, as the API works it out
   * (api/index.ts, auth/responsible.ts): the person responsible for the account (`line`) and for
   * the workspace or account (`group`), so accounts and workspaces one person makes share that
   * person's turn; in the demo, the visitor and their address. Absent, the pool goes by `person`
   * and `workspace`
   */
  line?: string;
  group?: string;
  signal: AbortSignal;
  /** the route's permission checked again (route.ts), for a write after an await */
  recheck?: () => void;
  /** the route's answer, worked out and kept in the transaction that writes (route.ts) */
  settle?: (written: unknown) => void;
  /** set at the first write step: from then on the request is not aborted */
  writing?: boolean;
  /**
   * work that stopped is tried again rather than remembered (results.ts): asked
   * with `Cache-Control: no-cache` (Ask again), and on every act, which is asked for on purpose
   */
  askingAgain?: boolean;
  /**
   * what the files a task had to parse cost the person, against the limit of what they asked for
   * (api/index.ts): a search that re-reads two workbooks is not one search's worth of work
   */
  chargeParses?: (parsed: number) => void;
  /** what folding a sheet for a search cost the person, as searches (api/index.ts) */
  chargeFinds?: (folded: number) => void;
}

const storage = new AsyncLocalStorage<RequestContext>();

export function currentRequest(): RequestContext | undefined {
  return storage.getStore();
}

/**
 * Call in the transaction that writes, after any await: the person may have
 * been removed from the workspace, or lost the role, while the engine worked.
 * Refuses as the route would have; does nothing outside a request.
 */
export function stillAllowed(): void {
  const request = storage.getStore();
  if (!request) return;
  request.writing = true;
  request.recheck?.();
}

/**
 * Call last in the transaction that writes what the request asked for, with
 * what it wrote: the request's answer is worked out and kept with the write
 * (route.ts). What every route read before its waits (the session or token it
 * came with, the person's role) is checked again first, so a write that
 * relied on it is refused and rolled back. Does nothing outside a request.
 */
export function settle(written: unknown): void {
  const request = storage.getStore();
  if (!request) return;
  stillAllowed();
  request.settle?.(written);
}

/**
 * Work that follows a commit (checks, key outputs moved to the new version):
 * done outside the request, so a client that goes away does not cancel it and
 * its tasks are not counted as the person's, and it never throws, so it cannot
 * change an answer already decided. A failure is logged; `repair` then puts
 * right what it left (checks recorded as not run), and is logged in its turn.
 */
export async function afterCommit(
  log: { error(message: string, fields?: Record<string, unknown>): void },
  what: string,
  work: () => Promise<void>,
  repair?: () => void,
): Promise<void> {
  try {
    await storage.exit(work);
  } catch (error) {
    log.error(`After a write, ${what} failed`, errorFields(error));
    try {
      repair?.();
    } catch (again) {
      log.error(`After a write, putting right ${what} failed`, errorFields(again));
    }
  }
}

/** Run work as if for a request, in tests and scripts. */
export function asRequest<T>(context: RequestContext, fn: () => T): T {
  return storage.run(context, fn);
}

/**
 * Middleware: the rest of the request runs with its context. `person` names
 * who asked, as the rate limits do; it is read when a task starts.
 */
export function requestContext(person: (req: Request, res: Response) => string) {
  return (req: Request, res: Response, next: NextFunction): void => {
    const gone = new AbortController();
    const context: RequestContext = {
      person: () => person(req, res),
      signal: gone.signal,
      askingAgain: req.method !== 'GET' || /\bno-cache\b/i.test(req.get('cache-control') ?? ''),
    };
    // a write that has started is finished, and its answer kept, whoever is still waiting
    res.once('close', () => {
      if (!res.writableFinished && !context.writing) gone.abort();
    });
    storage.run(context, next);
  };
}
