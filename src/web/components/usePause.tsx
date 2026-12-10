/**
 * After the server refuses a comment or a review for coming too fast (429): its words go in a few
 * seconds, so the place it was sent from also says, until then, the time the person can try again,
 * and holds the button back. What they typed stays. The server's pause is the person's, for every
 * comment box (or every review), so it is kept for this tab and still said after a reload.
 */
import { useEffect, useId, useState, type ReactElement } from 'react';
import { toApiError } from '../api/client';
import { clockTime } from '../format';
import { keptStorage } from './useKeptText';

/** What is paused: the verb said in "You can … again at", and where its end is kept. */
type Paused = 'comment' | 'review';

function keptPause(what: Paused): Date | null {
  const at = new Date(keptStorage.read(`${what}-pause-until`));
  return at.getTime() > Date.now() ? at : null;
}

export interface Pause {
  /** for the post button: the note saying why it waits, while it does */
  describedBy: string | undefined;
  paused: boolean;
  /** shown under the box while paused */
  note: ReactElement | null;
  /** remembers a refused post when it was a 429 with Retry-After */
  notice: (e: unknown) => void;
}

export function usePause(what: Paused): Pause {
  const id = useId();
  const [until, setUntil] = useState<Date | null>(() => keptPause(what));
  useEffect(() => {
    if (!until) return undefined;
    const timer = setTimeout(() => setUntil(null), until.getTime() - Date.now());
    return () => clearTimeout(timer);
  }, [until]);
  const notice = (e: unknown): void => {
    const error = toApiError(e);
    if (error.status !== 429 || error.retryAfterSeconds === null) return;
    const at = new Date(Date.now() + error.retryAfterSeconds * 1000);
    keptStorage.write(`${what}-pause-until`, at.toISOString());
    setUntil(at);
  };
  return {
    describedBy: until ? id : undefined,
    paused: until !== null,
    note: until ? (
      <div className="small warn-text" id={id}>
        You can {what} again at {clockTime(until)}.
      </div>
    ) : null,
    notice,
  };
}
