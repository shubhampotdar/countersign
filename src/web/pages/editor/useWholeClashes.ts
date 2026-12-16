/**
 * Clashes of putting edits on a newer version, fetched whole where the preview cut them short: a
 * clash cut short cannot be decided (ConflictCard holds it), so without this "Put my edits on
 * version N" could never be pressed. A whole clash is kept only for the clash as shown when it was
 * asked for; one the server no longer has (404: the draft moved, or the edits changed) asks for
 * the preview again.
 */
import { useState } from 'react';
import type { MergeConflict, ShownConflict } from '../../../shared/api/engine';
import { errorCode, toApiError } from '../../api/client';
import type { WholeAsk } from '../merge/ConflictCard';

const CHANGED_WORDS =
  'This clash changed since it was shown: it is being compared again. Look at it again before deciding.';

interface Whole {
  /** the clash as shown when it was fetched whole */
  shown: string;
  conflict: MergeConflict;
}

export interface WholeClashes {
  /** the clash whole, if fetched for it as it is shown now */
  wholeOf: (conflict: ShownConflict) => MergeConflict | undefined;
  askOf: (conflict: ShownConflict) => WholeAsk | undefined;
  showWhole: (conflict: ShownConflict) => void;
}

export function useWholeClashes(
  fetchWhole: (conflictId: string) => Promise<MergeConflict>,
  compareAgain: () => void,
): WholeClashes {
  const [wholes, setWholes] = useState<Readonly<Record<string, Whole>>>({});
  const [asks, setAsks] = useState<Readonly<Record<string, WholeAsk>>>({});
  const wholeOf = (conflict: ShownConflict): MergeConflict | undefined => {
    const whole = wholes[conflict.id];
    return whole && whole.shown === JSON.stringify(conflict) ? whole.conflict : undefined;
  };
  const showWhole = (conflict: ShownConflict): void => {
    const shown = JSON.stringify(conflict);
    setAsks((was) => ({ ...was, [conflict.id]: { busy: true } }));
    fetchWhole(conflict.id).then(
      (whole) => {
        setWholes((was) => ({ ...was, [conflict.id]: { shown, conflict: whole } }));
        setAsks(({ [conflict.id]: _done, ...rest }) => rest);
      },
      (error: unknown) => {
        const failure = toApiError(error);
        const gone = errorCode(failure) === 'not_found';
        setAsks((was) => ({
          ...was,
          [conflict.id]: { busy: false, error: gone ? CHANGED_WORDS : failure.message },
        }));
        if (gone) compareAgain();
      },
    );
  };
  return { wholeOf, askOf: (conflict) => asks[conflict.id], showWhole };
}
