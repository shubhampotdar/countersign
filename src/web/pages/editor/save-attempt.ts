/**
 * The editor's save, as a keyed attempt (api/keyed-attempt.ts): kept with the version it was made
 * on and the edits it sent, until its outcome is known, so a reload during "Still saving" asks the
 * server the same question instead of guessing. The attempt keeps the edits it sent: editing
 * stays open meanwhile, and once it is done only those are the save's (edits-since.ts).
 */
import { VersionView } from '../../../shared/api/records';
import type { ApiError } from '../../api/client';
import { useKeyedAttempt, type AttemptOutcome } from '../../api/keyed-attempt';
import { KEPT } from '../../kept';

/** What is known of the last save. */
export type SaveOutcome = AttemptOutcome;

interface Saving {
  /** the version the save was made on */
  savingOn: number;
  /** the edits it sent, as the editor gave them: the save's own, once it is done */
  sent: unknown;
}

function readSaving(about: unknown): Saving | null {
  if (typeof about !== 'object' || about === null) return null;
  if (!('savingOn' in about) || typeof about.savingOn !== 'number') return null;
  return { savingOn: about.savingOn, sent: 'sent' in about ? about.sent : null };
}

export interface SaveAttempt {
  outcome: SaveOutcome;
  /**
   * what the save whose outcome is not known yet sent (null when none is pending): the save's own
   * edits, which Discard cannot take back meanwhile
   */
  sending: unknown;
  /** the version the pending save was made on (null when none is pending) */
  pendingOn: number | null;
  /**
   * the key for a save made on `savingOn` sending `sent`: the pending one's (and what it first
   * sent), or a new one, kept at once with what it sends
   */
  begin: (savingOn: number, sent: unknown) => string;
  /** the save's answer came (whatever it was): nothing is pending */
  end: () => void;
  /** for useAction's `handled`: see KeyedAttempt.failed */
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
  const attempt = useKeyedAttempt(KEPT.attempt(draftId), readSaving, (about, answer) => {
    const made = VersionView.safeParse(answer);
    done(about.sent, made.success ? made.data : null);
  });
  return {
    outcome: attempt.outcome,
    sending: attempt.pending?.sent ?? null,
    pendingOn: attempt.pending?.savingOn ?? null,
    begin: (savingOn, sent) =>
      attempt.begin({ savingOn, sent }, (pending) => pending.savingOn === savingOn),
    end: attempt.end,
    failed: attempt.failed,
    checkAgain: attempt.checkAgain,
  };
}
