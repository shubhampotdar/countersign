/**
 * The engine's operations that read or write a file run one at a time in a
 * process. Each is held to a memory budget on the costliest file the limits
 * accept (benchmarks/engine/bar.ts), but run side by side, as a caller's
 * `Promise.all` over three versions or two requests at once would, their
 * peaks add up: three documents at the node limit read together need more
 * than a gigabyte of trees. The work is computation on one thread, so taking
 * turns costs no time overall. An operation called from inside another
 * (`applyEdits` calls `applyEditsDetailed`) runs at once, as part of it.
 */
import { AsyncLocalStorage } from 'node:async_hooks';

const inside = new AsyncLocalStorage<boolean>();
let last: Promise<unknown> = Promise.resolve();

/** Run `operation` once every operation queued before it has settled. */
export function oneAtATime<T>(operation: () => Promise<T>): Promise<T> {
  if (inside.getStore()) return operation();
  const turn = last.then(() => inside.run(true, operation));
  last = turn.then(
    () => undefined,
    () => undefined,
  );
  return turn;
}
