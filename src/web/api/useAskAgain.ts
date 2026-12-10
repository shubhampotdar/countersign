/**
 * Asking again while the server says its work is still going (the merged file still being
 * checked): each answer that says so is followed by another ask, after a gap that grows to a
 * ceiling. It is each new answer that schedules the next ask, so an answer that says the same as
 * the last still asks again. It stops when an answer says the work is done, when an ask fails (the
 * page offers Retry, and the answer that brings starts it again) and when the person leaves.
 */
import { useEffect, useRef } from 'react';

/** The first gap; the server itself waits up to 10 s before it answers "still working". */
export const ASK_AGAIN_FIRST_MS = 500;
/** The longest gap between asks. */
export const ASK_AGAIN_MOST_MS = 5000;

/** The gap before the ask after `round` answers that said "still working". */
export function askAgainGap(round: number): number {
  return Math.min(ASK_AGAIN_FIRST_MS * 2 ** round, ASK_AGAIN_MOST_MS);
}

/**
 * @param answer the latest answer: a new object each time the server answers, even with the same
 *   words, and the same object after a failed ask
 * @param stillWorking whether that answer says the work is still going
 * @param ask asks again; its answer comes back as a new `answer`
 */
export function useAskAgain(answer: object | null, stillWorking: boolean, ask: () => void): void {
  const round = useRef(0);
  useEffect(() => {
    if (answer === null || !stillWorking) {
      round.current = 0;
      return undefined;
    }
    const timer = setTimeout(ask, askAgainGap(round.current));
    round.current += 1;
    return () => clearTimeout(timer);
  }, [answer, stillWorking, ask]);
}
