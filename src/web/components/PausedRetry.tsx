/**
 * In place of what could not be loaded because the server asked to be left alone for a while
 * (429): the wait counts down, the load is asked for again by itself when it is over, and Try
 * again is there meanwhile. A fixed "Try again in 40 seconds" left on screen goes stale, and with
 * nothing to press the page stays stuck.
 */
import { useEffect, useState, type ReactElement } from 'react';
import type { ApiError } from '../api/client';

/** How long to wait when the server did not say: long enough not to be refused again at once. */
const UNSAID_WAIT_SECONDS = 10;

const seconds = (n: number): string => `${n} second${n === 1 ? '' : 's'}`;

export function PausedRetry({
  error,
  onRetry,
  testId,
}: {
  /** the 429; a new one, refused again, starts the wait over */
  error: ApiError;
  onRetry: () => void;
  testId: string;
}): ReactElement {
  const wait = error.retryAfterSeconds ?? UNSAID_WAIT_SECONDS;
  // one wait per refusal, timed from when it came, not from each second shown
  const [clock, setClock] = useState<{ for: ApiError; ends: number; now: number } | null>(null);
  useEffect(() => {
    const ends = Date.now() + wait * 1000;
    const read = (): void => setClock({ for: error, ends, now: Date.now() });
    const first = setTimeout(read, 0);
    const shown = setInterval(read, 1000);
    const retry = setTimeout(onRetry, wait * 1000);
    return () => {
      clearTimeout(first);
      clearInterval(shown);
      clearTimeout(retry);
    };
  }, [error, wait, onRetry]);
  // until the clock is first read for this refusal, the whole wait is left
  const left =
    clock && clock.for === error ? Math.max(0, Math.ceil((clock.ends - clock.now) / 1000)) : wait;
  return (
    <div className="banner warn" data-testid={testId}>
      <span className="grow">
        {/* said once: a count in a live region would be read out again every second */}
        <output>
          Too many requests for now: asked again by itself when the wait is over.
        </output>{' '}
        <span className="muted">
          {left > 0 ? `Asking again in ${seconds(left)}.` : 'Asking again…'}
        </span>
      </span>
      <button type="button" className="btn sm" onClick={onRetry}>
        Try again
      </button>
    </div>
  );
}
