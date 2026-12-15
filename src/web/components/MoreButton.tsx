/** "Show more" under a list read a page at a time; nothing when the whole list is shown. */
import type { ReactElement } from 'react';
import type { ApiError } from '../api/client';
import { ErrorState } from './states';
import { BusyButton } from './BusyButton';

export function MoreButton({
  more,
  busy,
  error = null,
  label = 'Show more',
}: {
  more: (() => void) | null;
  busy: boolean;
  /** why the last "Show more" failed; it can be tried again */
  error?: ApiError | null;
  /** says what more there is, where a page has more than one such list */
  label?: string;
}): ReactElement | null {
  if (!more) return null;
  return (
    <div className="list-item col" style={{ alignItems: 'flex-start' }}>
      {error ? <ErrorState error={error} /> : null}
      <BusyButton type="button" className="btn sm ghost" busy={busy} onClick={more}>
        {busy ? 'Loading…' : label}
      </BusyButton>
    </div>
  );
}
