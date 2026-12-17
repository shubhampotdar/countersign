/**
 * A read never fails because an act would be refused. Engine work a read
 * meets (a merge over the budget, a file over a limit lowered since, a
 * worker that stopped, a task out of time) is said on the page as a
 * `Refusal`, where that work would have shown; the act itself (the merge
 * preview, the merge) still answers the refusal as an error.
 */
import type { Refusal } from '../../shared/api/records';
import { HttpError, Refusal as EngineRefusal } from '../errors';
import { errorFields, isContractBreach, type Logger } from '../log';

/** Said when the merge stopped (a worker stopped in it, the server was busy). */
export const MERGE_NOT_CHECKED =
  'The merge could not be worked out, so merging waits. Ask again to work it out again.';

/** Said when the comparison stopped. */
export const CHANGES_NOT_CHECKED =
  'The changes could not be compared. Ask again to compare them again.';

/** Said when reading the key outputs stopped. */
export const OUTPUTS_NOT_CHECKED =
  'The key outputs could not be read. Ask again to read them again.';

/**
 * Said by a list for a comparison nobody has made yet: a list never waits on
 * the engine. Opening the request (or the version) compares them.
 */
export const NOT_COMPARED_YET: Refusal = {
  kind: 'not_checked',
  message: 'Not compared yet. Open it to compare the changes.',
};

/** A list's count stored by the comparison as it was before it changed, shown until compared again. */
export const COUNTED_EARLIER: Refusal = {
  kind: 'not_checked',
  message: 'Counted before the comparison changed. Open it to compare again.',
};

/** Refusals that are the server's, not the asker's: said on a read, never failing it. */
const SERVER_SIDE = new Set(['too_large', 'timed_out', 'unavailable', 'rate_limited']);

/**
 * What a read says for an error its engine work met; `notChecked` is the
 * sentence for work that stopped. Errors that are the asker's (a version of
 * another file, a request they may not see) are not engine refusals:
 * undefined, and the read refuses as ever.
 */
export function readRefusal(error: unknown, notChecked: string): Refusal | undefined {
  if (error instanceof HttpError) {
    if (error.code === 'too_large') return { kind: 'too_large', message: error.message };
    // the machine was busy, not the file too large: its words offer asking again
    if (error.code === 'timed_out') return { kind: 'timed_out', message: error.message };
    // the engine refused a file it was given as invalid: no fault of the person reading
    if (error instanceof EngineRefusal && error.code === 'invalid_request')
      return { kind: 'unreadable', message: error.message };
    if (!SERVER_SIDE.has(error.code)) return undefined;
    // the server's own words first (a busy server), then what asking again does
    return { kind: 'not_checked', message: `${error.message} ${notChecked}` };
  }
  // a worker stopped, or the engine threw: not a pass, and not the asker's doing
  return { kind: 'not_checked', message: notChecked };
}

/** What engine work gave a read, or what it says instead. */
export type Attempted<T> = { ok: true; value: T } | { ok: false; refusal: Refusal };

/**
 * Run a read's engine work. A refusal of the server's is logged and given
 * back to be said; anything that is the asker's is thrown, as before.
 */
export async function attempt<T>(
  log: Logger,
  what: string,
  notChecked: string,
  work: () => Promise<T>,
): Promise<Attempted<T>> {
  try {
    return { ok: true, value: await work() };
  } catch (error) {
    const refusal = readRefusal(error, notChecked);
    if (!refusal) throw error;
    // a breach of the contract is a bug in the server or the engine: said on the page, and loudly here
    const level = isContractBreach(error) ? 'error' : 'warn';
    log[level](`${what}: said on the page`, { kind: refusal.kind, ...errorFields(error) });
    return { ok: false, refusal };
  }
}

/** The value, or `fallback` when the work was refused. */
export const valueOr = <T>(attempted: Attempted<T>, fallback: T): T =>
  attempted.ok ? attempted.value : fallback;
