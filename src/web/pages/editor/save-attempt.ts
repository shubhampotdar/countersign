/**
 * A save whose answer was lost has an outcome only the server knows. Each save is one attempt
 * with its own idempotency key, kept with the edits (per person, per draft) until its outcome is
 * known, so a reload during "Still saving" asks the server the same question instead of guessing:
 * done (the save went through), nothing written (the edits are kept, to save again), or no word
 * (the app says it cannot tell, and offers to check again). It never says nothing was saved, or
 * that someone else saved, without knowing. The attempt keeps the edits it sent: editing stays
 * open meanwhile, and once it is done only those are the save's (edits-since.ts).
 */
import { useCallback, useEffect, useRef, useState } from 'react';
import { untilKnown, WRITE_TIME_LIMIT_MS, type ApiError } from '../../api/client';
import { VersionView } from '../../../shared/api/records';
import { KEPT, readKept, writeKept } from '../../kept';

interface Attempt {
  key: string;
  /** the version the save was made on */
  savingOn: number;
  /** the edits it sent, as the editor gave them: the save's own, once it is done */
  sent: unknown;
}

/** What is known of the last save. */
export type SaveOutcome =
  /** nothing to say: no save, or one whose answer came */
  | { state: 'none' }
  /** a save kept from before a reload is being asked about */
  | { state: 'checking' }
  /** the server says nothing was written: the edits are kept, to save again */
  | { state: 'not-made' }
  /** the server could not say: it may or may not have gone through */
  | { state: 'unknown'; words: string }
  /** the server knows, but the person can no longer open the draft it was for */
  | { state: 'out-of-reach'; words: string };

function readAttempt(draftId: number): Attempt | null {
  const text = readKept(KEPT.attempt(draftId));
  if (!text) return null;
  try {
    const kept: unknown = JSON.parse(text);
    if (
      typeof kept === 'object' &&
      kept !== null &&
      'key' in kept &&
      typeof kept.key === 'string' &&
      'savingOn' in kept &&
      typeof kept.savingOn === 'number'
    ) {
      return { key: kept.key, savingOn: kept.savingOn, sent: 'sent' in kept ? kept.sent : null };
    }
  } catch {
    // unreadable: as if there were none
  }
  return null;
}

function keepAttempt(draftId: number, attempt: Attempt | null): void {
  writeKept(KEPT.attempt(draftId), attempt ? JSON.stringify(attempt) : '');
}

export interface SaveAttempt {
  outcome: SaveOutcome;
  /**
   * the key for a save made on `savingOn` sending `sent`: the pending one's, or a new one, kept at
   * once with what it sends
   */
  begin: (savingOn: number, sent: unknown) => string;
  /** the save's answer came (whatever it was): nothing is pending */
  end: () => void;
  /**
   * for useAction's `handled`: takes "nothing written" and "cannot tell"; any other answer
   * ends the attempt, for the page to handle
   */
  failed: (error: ApiError) => boolean;
  /** asks the server again what became of the pending save */
  checkAgain: () => void;
}

/**
 * `done`: the pending save went through (found out after a reload, or by checking again), with
 * the edits it sent and the version it made (null if the server's answer does not say).
 */
export function useSaveAttempt(
  draftId: number,
  done: (sent: unknown, made: VersionView | null) => void,
): SaveAttempt {
  const [pending, setPending] = useState<Attempt | null>(() => readAttempt(draftId));
  const [outcome, setOutcome] = useState<SaveOutcome>(() =>
    pending ? { state: 'checking' } : { state: 'none' },
  );
  const onDone = useRef(done);
  useEffect(() => {
    onDone.current = done;
  });

  const settle = useCallback(
    (to: SaveOutcome) => {
      if (to.state !== 'unknown') {
        keepAttempt(draftId, null);
        setPending(null);
      }
      setOutcome(to);
    },
    [draftId],
  );

  const ask = useCallback(
    (attempt: Attempt, signal: AbortSignal) => {
      untilKnown<unknown>(attempt.key, { signal, budgetMs: WRITE_TIME_LIMIT_MS })
        .then((answer) => {
          settle({ state: 'none' });
          const made = VersionView.safeParse(answer);
          onDone.current(attempt.sent, made.success ? made.data : null);
        })
        .catch((e: unknown) => {
          if (signal.aborted) return;
          const error = e as ApiError;
          if (error.reason === 'not-made') settle({ state: 'not-made' });
          else if (error.reason === 'out-of-reach')
            settle({ state: 'out-of-reach', words: error.message });
          else if (error.reason === 'outcome-unknown')
            settle({ state: 'unknown', words: error.message });
          // refused under its key (the draft closed meanwhile): its answer came, said by the page
          else if (error.reason === 'refused') settle({ state: 'none' });
          // the session ended while asking: kept, asked again once the person is back
          else settle({ state: 'unknown', words: error.message });
        });
    },
    [settle],
  );

  // a save kept from before a reload: its outcome is asked for first
  const [askedOnOpen] = useState(pending);
  const [checks, setChecks] = useState(0);
  useEffect(() => {
    const attempt = checks === 0 ? askedOnOpen : readAttempt(draftId);
    if (!attempt) return;
    const controller = new AbortController();
    ask(attempt, controller.signal);
    return () => controller.abort();
  }, [askedOnOpen, checks, draftId, ask]);

  return {
    outcome,
    begin: (savingOn, sent) => {
      // the same save sent again keeps its key (and what it first sent): the server gives its
      // first outcome
      const attempt =
        pending?.savingOn === savingOn ? pending : { key: crypto.randomUUID(), savingOn, sent };
      keepAttempt(draftId, attempt);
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
      // only the server's own refusal ends the attempt; a session ended or a page gone mid-save
      // keeps it, so the next save of these edits asks what became of it instead of saving twice
      if (error.reason === 'refused') settle({ state: 'none' });
      return false;
    },
    checkAgain: () => {
      setOutcome({ state: 'checking' });
      setChecks((n) => n + 1);
    },
  };
}
