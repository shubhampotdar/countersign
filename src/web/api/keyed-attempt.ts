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
  /** the server has nothing under the key so far: sending again (with it) is safe */
  | { state: 'not-made' }
  /** the server could not say: it may or may not have gone through */
  | { state: 'unknown'; words: string }
  /** the server knows, but the person can no longer open what it was for */
  | { state: 'out-of-reach'; words: string };

interface Kept<T> {
  key: string;
  about: T;
  /** when it was last sent (ms): past the server's keeping time, "none" cannot tell */
  sentAt: number;
  /**
   * the server had nothing under the key so far: nothing to ask about or say on opening, but
   * sending the same write again (after a reload too) uses this key, since the first send may
   * still be on its way and the server makes a key once
   */
  notMade?: true;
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
    // kept before the time was: as if sent long ago, so "none" is not taken as "not made"
    const sentAt = 'sentAt' in kept && typeof kept.sentAt === 'number' ? kept.sentAt : 0;
    const notMade = 'notMade' in kept && kept.notMade === true ? { notMade: true as const } : {};
    return about === null ? null : { key: kept.key, about, sentAt, ...notMade };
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
  const [opened] = useState(() => readAttempt(where, read));
  // not made so far: kept only to send again under the same key, not pending
  const [pending, setPending] = useState<Kept<T> | null>(opened?.notMade ? null : opened);
  const [notMade, setNotMade] = useState<Kept<T> | null>(opened?.notMade ? opened : null);
  const current = useRef(pending);
  useEffect(() => {
    current.current = pending;
  });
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
    (to: AttemptOutcome, attempt: Kept<T> | null = current.current) => {
      if (to.state === 'not-made' && attempt) {
        // perhaps still on its way: kept (across a reload too) so the same write sent again goes
        // under the same key, which the server makes once however many times it arrives
        const held = { ...attempt, notMade: true as const };
        keep(held);
        setNotMade(held);
        setPending(null);
      } else if (to.state !== 'unknown') {
        keep(null);
        setNotMade(null);
        setPending(null);
      }
      setOutcome(to);
    },
    [keep],
  );

  const ask = useCallback(
    (attempt: Kept<T>, signal: AbortSignal) => {
      untilKnown<unknown>(attempt.key, {
        signal,
        budgetMs: WRITE_TIME_LIMIT_MS,
        sentAt: attempt.sentAt,
      })
        .then((answer) => {
          settle({ state: 'none' });
          onDone.current(attempt.about, answer);
        })
        .catch((e: unknown) => {
          if (signal.aborted) return;
          const error = e as ApiError;
          if (error.reason === 'not-made') settle({ state: 'not-made' }, attempt);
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
    if (!attempt || attempt.notMade) return;
    const controller = new AbortController();
    ask(attempt, controller.signal);
    return () => controller.abort();
  }, [askedOnOpen, checks, where, ask]);

  return {
    outcome,
    pending: pending?.about ?? null,
    begin: (about, same) => {
      // the same key sent again: the server keeps it from this send on, if it had let it go
      const before = pending ?? notMade;
      const attempt: Kept<T> =
        before && same(before.about)
          ? { key: before.key, about: before.about, sentAt: Date.now() }
          : { key: crypto.randomUUID(), about, sentAt: Date.now() };
      keep(attempt);
      setNotMade(null);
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
