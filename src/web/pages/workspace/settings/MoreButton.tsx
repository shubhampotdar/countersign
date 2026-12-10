/** "Show more" under a list read a page at a time; nothing on its last page. */
import type { ReactElement } from 'react';

export function MoreButton({
  more,
  busy,
}: {
  more: (() => void) | null;
  busy: boolean;
}): ReactElement | null {
  if (!more) return null;
  return (
    <div className="list-item">
      <button type="button" className="btn sm ghost" disabled={busy} onClick={more}>
        {busy ? 'Loading…' : 'Show more'}
      </button>
    </div>
  );
}
