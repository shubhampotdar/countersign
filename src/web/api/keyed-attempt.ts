/**
 * A write the contract sends with an idempotency key (a save, an upload, a new file, a merge, a
 * draft from a returned copy) has an outcome only the server knows once its answer is lost. Each
 * is one attempt: its key is kept (per person, in the kept store) with what the page needs to
 * show its outcome, until the server's own answer. Sending again uses the same key, so the server
 * gives its first outcome; "cannot tell" offers Check again, which asks the key's status; and when
 * the status says done (found by checking again, or on coming back to the page after a reload),
 * the page is told and shows the outcome with nothing more from the person. It never says nothing
 * was done, or that someone else did it, without knowing.
 */
import { useCallback, useEffect, useRef, useState } from 'react';
import { readKept, writeKept } from '../kept';
import { untilKnown, WRITE_TIME_LIMIT_MS, type ApiError } from './client';

/** What is known of the last attempt. */
export type AttemptOutcome =
  /** nothing to say: no attempt, or one whose answer came */
  | { state: 'none' }
  /** an attempt kept from before (a reload), or Check again: the server is being asked */
  | { state: 'checking' }
  /** the server says nothing was written: what was entered is still there, to send again */
  | { state: 'not-made' }
  /** the server could not say: it may or may not have gone through */
  | { state: 'unknown'; words: string }
  /** the server knows, but the person can no longer open what it was for */
  | { state: 'out-of-reach'; words: string };

interface Kept<T> {
  key: string;
  about: T;
}

export interface KeyedAttempt<T> {
  outcome: AttemptOutcome;
  /** what the attempt whose outcome is not known yet was about; null when none is pending */
  pending: T | null;
  /**
   * the key to send `about` with: the pending attempt's when `same` says it is the same write
   * (its first outcome is then the answer), else a new one, kept at once
   */
  begin: (about: T, same: (pending: T) => boolean) => string;
  /** the write's own answer came (whatever it was): nothing is pending */
  end: () => void;
  /**
   * for useAction's `handled`: takes "nothing written", "cannot tell" and "out of reach"; only
   * the server's own refusal also ends the attempt, and is left to the page
   */
  failed: (error: ApiError) => boolean;
  /** asks the server again what became of the pending attempt */
  checkAgain: () => void;
}

function readAttempt<T>(where: string, read: (about: unknown) => T | null): Kept<T> | null {
  const text = readKept(where);
  if (!text) return null;
  try {
    const kept: unknown = JSON.parse(text);
    if (typeof kept !== 'object' || kept === null || !('key' in kept)) return null;
    if (typeof kept.key !== 'string') return null;
    const about = read('about' in kept ? kept.about : null);
    return about === null ? null : { key: kept.key, about };
  } catch {
    // unreadable: as if there were none
    return null;
  }
}

/**
 * `where`: the kept-store key for this write on this thing (KEPT.keyed or KEPT.attempt). `read`
 * reads what was kept back (null if it does not read as one). `done`: the pending attempt went
 * through (found out after a reload, or by checking again), with what it was about and its answer.
 */
export function useKeyedAttempt<T>(
  where: string,
  read: (about: unknown) => T | null,
  done: (about: T, answer: unknown) => void,
): KeyedAttempt<T> {
  const [pending, setPending] = useState<Kept<T> | null>(() => readAttempt(where, read));
  const [outcome, setOutcome] = useState<AttemptOutcome>(() =>
    pending ? { state: 'checking' } : { state: 'none' },
  );
  const onDone = useRef(done);
  const reader = useRef(read);
  useEffect(() => {
    onDone.current = done;
    reader.current = read;
  });

  const keep = useCallback(
    (attempt: Kept<T> | null) => writeKept(where, attempt ? JSON.stringify(attempt) : ''),
    [where],
  );
  const settle = useCallback(
    (to: AttemptOutcome) => {
      if (to.state !== 'unknown') {
        keep(null);
        setPending(null);
      }
      setOutcome(to);
    },
    [keep],
  );

  const ask = useCallback(
    (attempt: Kept<T>, signal: AbortSignal) => {
      untilKnown<unknown>(attempt.key, { signal, budgetMs: WRITE_TIME_LIMIT_MS })
        .then((answer) => {
          settle({ state: 'none' });
          onDone.current(attempt.about, answer);
        })
        .catch((e: unknown) => {
          if (signal.aborted) return;
          const error = e as ApiError;
          if (error.reason === 'not-made') settle({ state: 'not-made' });
          else if (error.reason === 'out-of-reach')
            settle({ state: 'out-of-reach', words: error.message });
          // refused under its key (what it was for closed meanwhile): its answer came, said by the page
          else if (error.reason === 'refused') settle({ state: 'none' });
          // cannot tell, or the session ended while asking: kept, asked again when the person says
          else settle({ state: 'unknown', words: error.message });
        });
    },
    [settle],
  );

  // an attempt kept from before a reload is asked about first; Check again asks once more
  const [askedOnOpen] = useState(pending);
  const [checks, setChecks] = useState(0);
  useEffect(() => {
    const attempt = checks === 0 ? askedOnOpen : readAttempt(where, reader.current);
    if (!attempt) return;
    const controller = new AbortController();
    ask(attempt, controller.signal);
    return () => controller.abort();
  }, [askedOnOpen, checks, where, ask]);

  return {
    outcome,
    pending: pending?.about ?? null,
    begin: (about, same) => {
      const attempt =
        pending && same(pending.about) ? pending : { key: crypto.randomUUID(), about };
      keep(attempt);
      setPending(attempt);
      setOutcome({ state: 'none' });
      return attempt.key;
    },
    end: () => settle({ state: 'none' }),
    failed: (error) => {
      if (error.reason === 'not-made') {
        settle({ state: 'not-made' });
        return true;
      }
      if (error.reason === 'outcome-unknown') {
        settle({ state: 'unknown', words: error.message });
        return true;
      }
      if (error.reason === 'out-of-reach') {
        settle({ state: 'out-of-reach', words: error.message });
        return true;
      }
      // only the server's own refusal ends the attempt; a session ended or a page gone mid-write
      // keeps it, so sending again asks what became of it instead of doing it twice
      if (error.reason === 'refused') settle({ state: 'none' });
      return false;
    },
    checkAgain: () => {
      setOutcome({ state: 'checking' });
      setChecks((n) => n + 1);
    },
  };
}

/** What a page's write was about, as plain values: the same write when they are all equal. */
export type About = Readonly<Record<string, string | number>>;

/** Reads `About` back from the kept store. */
export function readAbout(about: unknown): About | null {
  if (typeof about !== 'object' || about === null || Array.isArray(about)) return null;
  const entries = Object.entries(about);
  return entries.every(([, v]) => typeof v === 'string' || typeof v === 'number')
    ? (Object.fromEntries(entries) as About)
    : null;
}

/** For `begin`: the pending write is this one when what it was about is the same. */
export function sameAs(about: About): (pending: About) => boolean {
  return (pending) => JSON.stringify(pending) === JSON.stringify(about);
}
