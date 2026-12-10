/**
 * Which request engine work is done for, without passing it through every
 * workflow: who asked (an account, or an address without one), and a signal
 * that fires when the request's connection closes before its answer is sent.
 * The pool uses it to cap one person's tasks and to drop work nobody waits for.
 */
import { AsyncLocalStorage } from 'node:async_hooks';
import type { NextFunction, Request, Response } from 'express';

export interface RequestContext {
  /** read when a task starts: the account is known only once the request is signed in */
  person(): string;
  signal: AbortSignal;
  /** the route's permission checked again (route.ts), for a write after an await */
  recheck?: () => void;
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
  storage.getStore()?.recheck?.();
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
    res.once('close', () => {
      if (!res.writableFinished) gone.abort();
    });
    const context: RequestContext = { person: () => person(req, res), signal: gone.signal };
    storage.run(context, next);
  };
}
