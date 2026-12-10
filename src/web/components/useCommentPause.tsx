/**
 * After the server refuses a comment for coming too fast (429): the toast with its words goes in a
 * few seconds, so the box also says, until then, the time the person can comment again, and holds
 * the button back. What they typed stays in the box.
 */
import { useEffect, useId, useState, type ReactElement } from 'react';
import { toApiError } from '../api/client';
import { clockTime } from '../format';

export interface CommentPause {
  /** for the post button: the note saying why it waits, while it does */
  describedBy: string | undefined;
  paused: boolean;
  /** shown under the box while paused */
  note: ReactElement | null;
  /** remembers a refused post when it was a 429 with Retry-After */
  notice: (e: unknown) => void;
}

export function useCommentPause(): CommentPause {
  const id = useId();
  const [until, setUntil] = useState<Date | null>(null);
  useEffect(() => {
    if (!until) return undefined;
    const timer = setTimeout(() => setUntil(null), until.getTime() - Date.now());
    return () => clearTimeout(timer);
  }, [until]);
  const notice = (e: unknown): void => {
    const error = toApiError(e);
    if (error.status === 429 && error.retryAfterSeconds !== null)
      setUntil(new Date(Date.now() + error.retryAfterSeconds * 1000));
  };
  return {
    describedBy: until ? id : undefined,
    paused: until !== null,
    note: until ? (
      <div className="small warn-text" id={id}>
        You can comment again at {clockTime(until)}.
      </div>
    ) : null,
    notice,
  };
}
